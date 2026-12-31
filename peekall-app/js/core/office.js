// 바로뷰(PeekAll) — Phase 2 오피스 문서 파서 (100% 로컬 · 외부 전송 0)
// DOCX/DOCM: mammoth 1.13.1 (BSD-2-Clause, 로컬 번들) + 사전 ZIP 검사·정화 + DOMPurify
// XLSX/XLSM/XLS: SheetJS CE 0.20.3 (Apache-2.0, cdn.sheetjs.com 공식 배포본)
// PPTX/PPTM/HWPX: fflate(MIT) + 안전한 DOMParser (DOCTYPE/ENTITY 차단)
// 모든 ZIP 기반 형식은 파서에 넘기기 전에 parseZipDirectory()로 압축폭탄 한도를 검사합니다.
import DOMPurify from '../../vendor/dompurify/purify.es.mjs';
import { zipSync } from '../../vendor/fflate/fflate.esm.js';
import { AppError, CODES } from './errors.js';
import { LIMITS } from './limits.js';
import { parseZipDirectory, extractEntry } from './zip.js';
import { findDoctypeOrEntity } from './textformat.js';
import { readImageSize } from './imageinfo.js';
import { installImageSrcGuard, runWithImageGuard, sniffRasterMimeFromBase64, sniffRasterMimeFromBytes, canonicalRasterMime } from './imgurl.js';

const OFFICE_MAX_ROWS = 2000;
const OFFICE_MAX_COLS = 100;
const OFFICE_MAX_PARAS = 20000;
const OFFICE_MAX_BLOCKS = 5000;

/* ============================== 공통: 안전 ZIP ============================== */
function normPath(p) {
  const parts = String(p || '').replace(/\\/g, '/').split('/');
  const out = [];
  for (const seg of parts) {
    if (!seg || seg === '.') continue;
    if (seg === '..') { out.pop(); continue; }
    out.push(seg);
  }
  return out.join('/');
}

function openSafeZip(bytes) {
  const dir = parseZipDirectory(bytes); // ⚠ 압축 해제 전 Zip-Bomb 한도 검사 (DVE-102)
  const map = new Map();
  for (const e of dir.entries) {
    if (e.isDir) continue;
    map.set(normPath(e.name).toLowerCase(), e);
  }
  const read = (name) => {
    const key = normPath(name).toLowerCase();
    const e = map.get(key);
    if (!e) return null;
    return extractEntry(bytes, e); // 한도 재검증 + CRC32 검증
  };
  const readText = (name) => {
    const b = read(name);
    return b ? new TextDecoder('utf-8').decode(b) : null;
  };
  const has = (name) => map.has(normPath(name).toLowerCase());
  return { dir, map, entries: dir.entries, read, readText, has };
}

function scanOfficeFlags(zip, ext) {
  const names = Array.from(zip.map.keys());
  const hasMacros = ['docm', 'xlsm', 'pptm'].includes(ext) ||
    names.some((n) => n.endsWith('vbaproject.bin'));
  const hasActiveX = names.some((n) => /(^|\/)(activex|ctrlprops)(\/|$)/.test(n) || n.includes('/activex/'));
  const hasOle = names.some((n) => n.includes('/embeddings/') || n.includes('/oleobject'));
  const hasAltChunk = names.some((n) => n.includes('/altchunk'));
  let externalRels = 0;
  for (const n of names) {
    if (!n.endsWith('.rels')) continue;
    const txt = zip.readText(n) || '';
    const m = txt.match(/TargetMode\s*=\s*["']External["']/gi);
    if (m) externalRels += m.length;
  }
  return { hasMacros, hasActiveX, hasOle, hasAltChunk, externalRels };
}

function safeXmlBytes(bytes, key = 'err.office.invalidXml') {
  const text = typeof bytes === 'string' ? bytes : new TextDecoder('utf-8').decode(bytes);
  if (findDoctypeOrEntity(text).found) throw new AppError(CODES.UNSAFE, 'err.doctype');
  let doc;
  try {
    doc = new DOMParser().parseFromString(text, 'application/xml');
  } catch (_) {
    throw new AppError(CODES.CORRUPT, key);
  }
  if (!doc || doc.getElementsByTagName('parsererror').length > 0) {
    throw new AppError(CODES.CORRUPT, key);
  }
  return doc;
}

const local = (el) => (el && (el.localName || String(el.nodeName || '').replace(/^.*:/, ''))) || '';
const childEls = (el) => Array.from((el && el.children) || []);
const descendants = (el, name) => {
  const out = [];
  if (!el) return out;
  const all = el.getElementsByTagName('*');
  for (let i = 0; i < all.length; i++) if (local(all[i]) === name) out.push(all[i]);
  return out;
};

function parseRelsText(txt) {
  const out = new Map();
  if (!txt) return out;
  if (findDoctypeOrEntity(txt).found) return out;
  let doc;
  try { doc = new DOMParser().parseFromString(txt, 'application/xml'); } catch (_) { return out; }
  if (!doc || doc.getElementsByTagName('parsererror').length) return out;
  const all = doc.getElementsByTagName('*');
  for (let i = 0; i < all.length; i++) {
    const el = all[i];
    if (local(el) !== 'Relationship') continue;
    const id = el.getAttribute('Id');
    const target = el.getAttribute('Target');
    const mode = (el.getAttribute('TargetMode') || '').toLowerCase();
    const type = el.getAttribute('Type') || '';
    if (!id || !target) continue;
    if (mode === 'external' || /^(?:[a-z][a-z0-9+.-]*:|\/\/)/i.test(target)) continue; // 외부 대상 제외
    out.set(id, { target, type });
  }
  return out;
}

function resolvePart(baseDir, target) {
  const t = String(target || '').replace(/\\/g, '/');
  if (/^(?:[a-z][a-z0-9+.-]*:|\/\/)/i.test(t) || t.startsWith('/')) return null;
  const base = baseDir ? baseDir.split('/') : [];
  return normPath(base.concat(t.split('/')).join('/'));
}

function readRels(zip, relsPath) {
  const txt = zip.readText(relsPath);
  return parseRelsText(txt || '');
}

/* ============================== 공통: 이미지 안전 검사 ============================== */
function sniffImageMime(bytes, ext) {
  const e = String(ext || '').toLowerCase();
  if (e === 'jpg' || e === 'jpeg' || e === 'jpe' || e === 'jfif') return 'image/jpeg';
  if (e === 'png') return 'image/png';
  if (e === 'gif') return 'image/gif';
  if (e === 'webp') return 'image/webp';
  if (e === 'bmp' || e === 'dib') return 'image/bmp';
  if (e === 'svg') return 'image/svg+xml';
  return '';
}

function inspectOfficeImage(bytes, path) {
  const ext = (String(path || '').split('.').pop() || '').toLowerCase();
  // v3.5.1: 확장자가 틀려도(또는 확장자가 없어도) 매직 바이트로 실제 래스터 형식을 먼저 판별한다.
  let mime = sniffRasterMimeFromBytes(bytes) || sniffImageMime(bytes, ext);
  if (!mime) return null;
  if (bytes.length > 20 * 1024 * 1024) return null; // 이미지 항목 20MB 제한
  if (mime === 'image/svg+xml') {
    const txt = new TextDecoder('utf-8').decode(bytes);
    if (findDoctypeOrEntity(txt).found) return null;
    return { bytes, mime, width: null, height: null, activeSvg: /<script\b|\son[a-z]+\s*=|javascript:/i.test(txt) };
  }
  const size = readImageSize(bytes, mime === 'image/jpeg' ? 'jpeg' : mime.split('/')[1]);
  if (size && size.width && size.height && size.width * size.height > LIMITS.MAX_IMAGE_PIXELS) return null;
  return { bytes, mime, width: size ? size.width : null, height: size ? size.height : null };
}

/* ============================== HTML 정화 (DOCX 등) ============================== */
let hooksInstalled = false;
function installPurifyHooks() {
  if (hooksInstalled) return;
  hooksInstalled = true;
  DOMPurify.addHook('afterSanitizeAttributes', (node) => {
    if (!node || !node.tagName) return;
    const tag = node.tagName.toUpperCase();
    if (tag === 'A') {
      const href = node.getAttribute('href') || '';
      if (/^https?:\/\//i.test(href) || /^mailto:/i.test(href)) {
        node.setAttribute('target', '_blank');
        node.setAttribute('rel', 'noopener noreferrer nofollow');
        node.setAttribute('data-ext', '1');
      } else if (href.startsWith('#')) {
        node.setAttribute('data-anchor', '1');
      } else {
        node.removeAttribute('href');
      }
    }
    // v3.5.1: <img src> 내장 이미지 가드(blob: 동일 출처 · data:image 별칭 MIME · MIME 누락 시 매직 바이트 복원)는
    //         imgurl.js 공용 가드가 처리한다 (uponSanitizeAttribute 에서 정규화 · 차단, after 훅에서 alt 표시).
  });
  installImageSrcGuard(DOMPurify); // v3.5.1: 내장 사진 100% 허용(안전) · 외부·SVG 100% 차단
}

const OFFICE_PURIFY_CONFIG = {
  ALLOWED_TAGS: [
    'p', 'br', 'hr', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6',
    'ul', 'ol', 'li', 'table', 'thead', 'tbody', 'tfoot', 'tr', 'th', 'td', 'caption',
    'strong', 'b', 'em', 'i', 'u', 's', 'del', 'ins', 'sub', 'sup', 'small', 'mark',
    'blockquote', 'pre', 'code', 'a', 'img', 'figure', 'figcaption', 'span', 'div',
  ],
  ALLOWED_ATTR: ['href', 'src', 'alt', 'title', 'colspan', 'rowspan', 'align', 'start', 'class'],
  ALLOW_DATA_ATTR: false,
  ALLOWED_URI_REGEXP: /^(?:(?:https?|mailto):|#|data:image\/(?:png|jpeg|jpg|pjpeg|x-png|gif|webp|bmp|x-ms-bmp);base64,|blob:)/i,
  FORBID_TAGS: ['style', 'script', 'iframe', 'object', 'embed', 'form', 'button', 'select', 'textarea', 'meta', 'link', 'base', 'svg', 'math', 'video', 'audio', 'source', 'template', 'noscript'],
  FORBID_ATTR: ['style', 'srcset', 'action', 'formaction', 'xlink:href', 'onerror', 'onload', 'background', 'poster'],
  KEEP_CONTENT: true,
};

export function sanitizeOfficeHtml(html) {
  installPurifyHooks();
  return runWithImageGuard(() => DOMPurify.sanitize(String(html == null ? '' : html), OFFICE_PURIFY_CONFIG));
}

/* ============================== 1) DOCX / DOCM ============================== */
export async function parseDocx(bytes, ext = 'docx') {
  const zip = openSafeZip(bytes);
  if (!zip.has('word/document.xml')) throw new AppError(CODES.CORRUPT, 'err.office.docxInvalid');
  const flags = scanOfficeFlags(zip, ext);
  const mammoth = (typeof window !== 'undefined' && window.mammoth) || null;
  if (!mammoth || typeof mammoth.convertToHtml !== 'function') throw new AppError(CODES.UNKNOWN, 'err.DVE-107');

  // 매크로·ActiveX·OLE·altChunk·외부 관계를 제거한 사본을 mammoth에 전달 (원본 바이트는 건드리지 않음)
  const files = {};
  let stripped = 0;
  const removedRelIds = new Set();
  for (const [key, entry] of zip.map.entries()) {
    const name = normPath(entry.name);
    const lower = name.toLowerCase();
    if (!name || lower.includes('/../') || name.startsWith('../')) { stripped++; continue; }
    if (lower.endsWith('vbaproject.bin') || lower.includes('/activex/') || lower.includes('/embeddings/') || lower.includes('/altchunk') || lower.includes('/oleobject')) {
      stripped++; continue;
    }
    if (lower.endsWith('.rels')) {
      const txt = zip.readText(name) || '';
      if (/TargetMode\s*=\s*["']External["']/i.test(txt) || /aFChunk/i.test(txt)) {
        stripped++;
        let doc;
        try { doc = new DOMParser().parseFromString(txt, 'application/xml'); } catch (_) { doc = null; }
        if (doc && !doc.getElementsByTagName('parsererror').length) {
          for (const el of Array.from(doc.getElementsByTagName('*'))) {
            if (local(el) !== 'Relationship') continue;
            const mode = (el.getAttribute('TargetMode') || '').toLowerCase();
            const type = el.getAttribute('Type') || '';
            if (mode === 'external' || /afchunk/i.test(type)) {
              const rid = el.getAttribute('Id');
              if (rid) removedRelIds.add(rid);
              el.remove();
            }
          }
          files[name] = new TextEncoder().encode(new XMLSerializer().serializeToString(doc));
          continue;
        }
        files[name] = new TextEncoder().encode('<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>');
        continue;
      }
      files[name] = zip.read(name);
      continue;
    }
    files[name] = zip.read(name);
  }
  // 외부 관계(rId)를 지운 뒤 그 rId를 가리키는 본문 요소가 남으면 파서(mammoth·docx-preview)가 깨진다.
  // → 하이퍼링크는 글자만 남기고 껍데기를 벗기고, 그림·개체 참조는 통째로 제거한다.
  if (removedRelIds.size) {
    const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    for (const key of Object.keys(files)) {
      const lower = key.toLowerCase();
      if (!lower.endsWith('.xml') || lower.endsWith('.rels')) continue;
      const bytes = files[key];
      if (!bytes || !bytes.length) continue;
      const txt = new TextDecoder('utf-8').decode(bytes);
      if (!/r:(id|embed|link)\s*=/.test(txt)) continue;
      if (findDoctypeOrEntity(txt).found) continue;
      let doc;
      try { doc = new DOMParser().parseFromString(txt, 'application/xml'); } catch (_) { continue; }
      if (!doc || doc.getElementsByTagName('parsererror').length) continue;
      let changed = false;
      for (const el of Array.from(doc.getElementsByTagName('*'))) {
        const rid = el.getAttributeNS(REL_NS, 'id') || el.getAttributeNS(REL_NS, 'embed') || el.getAttributeNS(REL_NS, 'link') || el.getAttribute('r:id') || el.getAttribute('r:embed') || el.getAttribute('r:link');
        if (!rid || !removedRelIds.has(rid)) continue;
        const ln = local(el);
        const parent = el.parentNode;
        if (!parent) continue;
        if (ln === 'hyperlink') {
          while (el.firstChild) parent.insertBefore(el.firstChild, el);
          parent.removeChild(el);
        } else {
          // v3.5.1: 그림(r:embed·r:link)은 <a:blip> 만 지우면 blipFill 이 빈 껍데기로 남아
          //         docx-preview 의 parsePicture 가 깨진다(→ A4 페이지 보기 실패·간편 읽기로 대체).
          //         문단(p·run) 안쪽의 그림·그래픽 컨테이너(pic · drawing · pict · shape) 통째로 제거한다.
          let target = el;
          let n = parent;
          for (let hops = 0; hops < 10 && n && n !== doc.documentElement; hops++) {
            const nl = local(n);
            if (nl === 'p' || nl === 'r' || nl === 'hyperlink' || nl === 'body' || nl === 'tc' || nl === 'tbl') break;
            if (nl === 'pic' || nl === 'drawing' || nl === 'pict' || nl === 'shape' || nl === 'graphicFrame') target = n;
            n = n.parentNode;
          }
          if (target.parentNode) target.parentNode.removeChild(target);
        }
        changed = true;
      }
      if (changed) files[key] = new TextEncoder().encode(new XMLSerializer().serializeToString(doc));
    }
  }
  if (Object.keys(files).length === 0) throw new AppError(CODES.CORRUPT, 'err.office.docxInvalid');
  let zipped;
  try { zipped = zipSync(files, { level: 6 }); } catch (_) { throw new AppError(CODES.CORRUPT, 'err.office.docxInvalid'); }
  const ab = zipped.buffer.slice(zipped.byteOffset, zipped.byteOffset + zipped.byteLength);

  let result;
  try {
    result = await mammoth.convertToHtml({ arrayBuffer: ab }, {
      // v3.5.1: [Content_Types].xml 이 별칭 MIME(image/pjpeg·image/x-png…)을 주거나 누락돼도
      //         base64 본문의 매직 바이트로 실제 래스터 형식을 판별해 표준 data:image/... 로 복원한다.
      convertImage: mammoth.images.imgElement((image) => image.read('base64').then((data) => {
        const sniffed = sniffRasterMimeFromBase64(data);
        const declared = canonicalRasterMime(image.contentType);
        const type = sniffed || declared || image.contentType || 'application/octet-stream';
        return { src: `data:${type};base64,${data}` };
      })),
    });
  } catch (e) {
    throw new AppError(CODES.CORRUPT, 'err.office.docxInvalid', {}, String((e && e.message) || e).slice(0, 140));
  }
  const rawHtml = (result && result.value) || '';
  const html = sanitizeOfficeHtml(rawHtml);
  let paragraphs = 0, tables = 0, images = 0;
  try {
    const dd = new DOMParser().parseFromString(`<div id="r">${html}</div>`, 'text/html');
    paragraphs = dd.querySelectorAll('p').length;
    tables = dd.querySelectorAll('table').length;
    images = dd.querySelectorAll('img').length;
  } catch (_) { /* 통계 실패는 무시 */ }
  const warnings = Array.isArray(result && result.messages) ? result.messages.length : 0;
  // Phase 3: A4 페이지 보기(docx-preview)에도 같은 "정화 사본 ZIP"(매크로·ActiveX·OLE·altChunk·외부 관계 제거)만 넘긴다.
  return { html, warnings, stripped, flags, hasMacros: flags.hasMacros, paragraphs, tables, images, safeZip: zipped, activeBlocked: !!(flags.hasActiveX || flags.hasOle || flags.hasAltChunk || flags.externalRels > 0) };
}

/* ============================== 2) XLSX / XLSM / XLS ============================== */
function cellDisplay(cell) {
  if (!cell) return '';
  if (cell.w != null && String(cell.w) !== '') return String(cell.w);
  if (cell.v != null) return String(cell.v);
  if (cell.f) return '=' + cell.f;
  return '';
}

export function parseXlsx(bytes, ext = 'xlsx') {
  const flags = { hasMacros: ['xlsm'].includes(ext), hasActiveX: false, hasOle: false, hasAltChunk: false, externalRels: 0 };
  if (ext === 'xlsx' || ext === 'xlsm') {
    const zip = openSafeZip(bytes); // Zip-Bomb 선검사
    if (!zip.has('xl/workbook.xml')) throw new AppError(CODES.CORRUPT, 'err.office.xlsxInvalid');
    Object.assign(flags, scanOfficeFlags(zip, ext));
  }
  const XLSX = (typeof window !== 'undefined' && window.XLSX) || null;
  if (!XLSX || typeof XLSX.read !== 'function') throw new AppError(CODES.UNKNOWN, 'err.DVE-107');
  let wb;
  try {
    wb = XLSX.read(bytes, { type: 'array', cellFormula: true, cellNF: true, cellDates: false, bookVBA: false, sheetRows: OFFICE_MAX_ROWS + 1 });
  } catch (e) {
    const msg = String((e && e.message) || e);
    if (/password|encrypt/i.test(msg)) throw new AppError(CODES.ENCRYPTED, 'err.DVE-104');
    throw new AppError(CODES.CORRUPT, 'err.office.xlsxInvalid', {}, msg.slice(0, 140));
  }
  const names = Array.isArray(wb && wb.SheetNames) ? wb.SheetNames : [];
  if (!names.length) throw new AppError(CODES.CORRUPT, 'err.office.xlsxInvalid');
  const sheets = [];
  let formulaCount = 0;
  for (const name of names) {
    const ws = wb.Sheets[name];
    const rows = [];
    let totalRows = 0, totalCols = 0, truncated = false;
    if (ws && ws['!ref']) {
      let range;
      try { range = XLSX.utils.decode_range(ws['!ref']); } catch (_) { range = null; }
      if (range) {
        totalRows = range.e.r - range.s.r + 1;
        totalCols = range.e.c - range.s.c + 1;
        const maxR = Math.min(range.e.r, range.s.r + OFFICE_MAX_ROWS - 1);
        const maxC = Math.min(range.e.c, range.s.c + OFFICE_MAX_COLS - 1);
        truncated = totalRows > OFFICE_MAX_ROWS || totalCols > OFFICE_MAX_COLS;
        for (let r = range.s.r; r <= maxR; r++) {
          const row = [];
          let lastNonEmpty = -1;
          for (let c = range.s.c; c <= maxC; c++) {
            const addr = XLSX.utils.encode_cell({ r, c });
            const cell = ws[addr];
            if (cell && cell.f) formulaCount++;
            const txt = cellDisplay(cell);
            row.push(txt);
            if (txt !== '') lastNonEmpty = row.length - 1;
          }
          row.length = Math.max(0, lastNonEmpty + 1);
          rows.push(row);
        }
      }
    }
    // 꼬리의 빈 행 제거
    while (rows.length && rows[rows.length - 1].every((v) => v === '')) rows.pop();
    sheets.push({ name, rows, totalRows, totalCols, truncated });
  }
  return { sheets, active: 0, formulaCount, flags, hasMacros: flags.hasMacros, activeBlocked: !!(flags.hasActiveX || flags.hasOle || flags.externalRels > 0) };
}

/* ============================== 3) PPTX / PPTM ============================== */
function slideParagraphs(txBody) {
  const out = [];
  const ps = descendants(txBody, 'p');
  for (const p of ps) {
    let text = '';
    let bullet = false;
    let level = 0;
    for (const ch of childEls(p)) {
      if (local(ch) === 'pPr') {
        level = Math.max(0, Math.min(8, parseInt(ch.getAttribute('lvl') || '0', 10) || 0));
        if (descendants(ch, 'buChar').length || descendants(ch, 'buAutoNum').length || level > 0) bullet = true;
      }
    }
    for (const el of descendants(p, 't')) text += el.textContent || '';
    if (!text) {
      // a:br 확인
      for (const br of descendants(p, 'br')) text += '\n';
    }
    text = text.replace(/\s+$/g, '');
    if (text.trim() !== '') out.push({ text, bullet, level });
  }
  return out;
}

function tableRows(tblEl) {
  const rows = [];
  for (const tr of childEls(tblEl)) {
    if (local(tr) !== 'tr') continue;
    const row = [];
    for (const tc of childEls(tr)) {
      if (local(tc) !== 'tc') continue;
      const ps = descendants(tc, 'p');
      const parts = [];
      for (const p of ps) {
        let txt = '';
        for (const t of descendants(p, 't')) txt += t.textContent || '';
        if (txt.trim() !== '') parts.push(txt);
      }
      row.push(parts.join('\n'));
    }
    if (row.length) rows.push(row);
  }
  return rows;
}

function collectSlideXml(zip, slideXmlText, rels, images, imageCounter) {
  const doc = safeXmlBytes(slideXmlText);
  const slide = { title: '', paragraphs: [], tables: [], images: [], hasTitle: false };
  function addImageFromBlip(blip) {
    const rid = blip.getAttribute('r:embed') || blip.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed') || blip.getAttribute('embed');
    if (!rid) return;
    const rel = rels.get(rid);
    if (!rel) return;
    const target = resolvePart('ppt/slides', rel.target);
    if (!target || !zip.has(target)) return;
    const bytes = zip.read(target);
    if (!bytes) return;
    const info = inspectOfficeImage(bytes, target);
    if (!info) return;
    const key = `pptx-img-${imageCounter.n++}`;
    images.set(key, info);
    slide.images.push({ key, alt: target.split('/').pop() });
  }
  function walk(node) {
    for (const el of childEls(node)) {
      const name = local(el);
      if (name === 'sp') {
        const ph = descendants(el, 'ph')[0];
        const phType = ph ? (ph.getAttribute('type') || 'body') : '';
        const isTitle = phType === 'title' || phType === 'ctrTitle';
        for (const tx of childEls(el)) {
          if (local(tx) !== 'txBody') continue;
          const paras = slideParagraphs(tx);
          if (isTitle) {
            if (paras.length) {
              slide.hasTitle = true;
              if (!slide.title) slide.title = paras[0].text;
              for (let i = slide.title === paras[0].text ? 1 : 0; i < paras.length; i++) slide.paragraphs.push(paras[i]);
            }
          } else {
            for (const p of paras) slide.paragraphs.push(p);
          }
        }
      } else if (name === 'graphicFrame') {
        const tbl = descendants(el, 'tbl')[0];
        if (tbl) {
          const rows = tableRows(tbl);
          if (rows.length) slide.tables.push(rows);
        }
      } else if (name === 'pic') {
        const blips = descendants(el, 'blip');
        for (const b of blips) addImageFromBlip(b);
      } else if (name === 'AlternateContent') {
        const choice = childEls(el).find((c) => local(c) === 'Choice') || childEls(el)[0];
        if (choice) walk(choice);
      } else if (name === 'grpSp' || name === 'spTree' || name === 'contentPart') {
        walk(el);
      }
    }
  }
  const spTree = descendants(doc, 'spTree')[0] || doc.documentElement;
  walk(spTree);
  return slide;
}

function notesText(notesXmlText) {
  const doc = safeXmlBytes(notesXmlText);
  const parts = [];
  for (const sp of descendants(doc, 'sp')) {
    const ph = descendants(sp, 'ph')[0];
    const phType = ph ? (ph.getAttribute('type') || '') : '';
    if (phType === 'sldNum' || phType === 'hdr' || phType === 'ftr' || phType === 'dt') continue;
    for (const tx of childEls(sp)) {
      if (local(tx) !== 'txBody') continue;
      for (const p of slideParagraphs(tx)) parts.push(p.text);
    }
  }
  return parts.join('\n').trim();
}

export function parsePptx(bytes, ext = 'pptx') {
  const zip = openSafeZip(bytes); // Zip-Bomb 선검사
  if (!zip.has('ppt/presentation.xml')) throw new AppError(CODES.CORRUPT, 'err.office.pptxInvalid');
  const flags = scanOfficeFlags(zip, ext);
  const presText = zip.readText('ppt/presentation.xml');
  const pres = safeXmlBytes(presText);
  const presRels = readRels(zip, 'ppt/_rels/presentation.xml.rels');
  const slidePaths = [];
  for (const sld of descendants(pres, 'sldId')) {
    const rid = sld.getAttribute('r:id') || sld.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id') || '';
    const rel = presRels.get(rid);
    if (!rel) continue;
    const target = resolvePart('ppt', rel.target);
    if (target && zip.has(target) && !slidePaths.includes(target)) slidePaths.push(target);
  }
  if (!slidePaths.length) {
    const globbed = Array.from(zip.map.values())
      .map((e) => normPath(e.name))
      .filter((n) => /^ppt\/slides\/slide\d+\.xml$/i.test(n))
      .sort((a, b) => parseInt(a.match(/(\d+)\.xml$/i)[1], 10) - parseInt(b.match(/(\d+)\.xml$/i)[1], 10));
    slidePaths.push(...globbed);
  }
  if (!slidePaths.length) throw new AppError(CODES.CORRUPT, 'err.office.pptxInvalid');

  const images = new Map();
  const imageCounter = { n: 0 };
  const slides = [];
  for (let i = 0; i < slidePaths.length; i++) {
    const path = slidePaths[i];
    const xml = zip.readText(path);
    if (!xml) continue;
    const dir = path.slice(0, path.lastIndexOf('/'));
    const file = path.slice(path.lastIndexOf('/') + 1);
    const rels = readRels(zip, `${dir}/_rels/${file}.rels`);
    const slide = collectSlideXml(zip, xml, rels, images, imageCounter);
    slide.num = i + 1;
    // 발표자 노트
    const noteRel = Array.from(rels.values()).find((r) => /\/notesSlide$/i.test(r.type || ''));
    if (noteRel) {
      const np = resolvePart(dir, noteRel.target);
      if (np && zip.has(np)) {
        const nx = zip.readText(np);
        if (nx) { try { slide.notes = notesText(nx); } catch (_) { slide.notes = ''; } }
      }
    }
    slides.push(slide);
  }
  return {
    slides,
    images: Array.from(images.entries()).map(([key, v]) => ({ key, ...v })),
    flags,
    hasMacros: flags.hasMacros,
    activeBlocked: !!(flags.hasActiveX || flags.hasOle || flags.hasAltChunk || flags.externalRels > 0),
  };
}

/* ============================== 4) HWPX (KS X 6101 ZIP+XML) ============================== */
function hwpxParagraphContent(pEl, blocks, images, imageCounter) {
  let text = '';
  function walk(node) {
    for (const el of childEls(node)) {
      const name = local(el);
      if (name === 'tbl') {
        const rows = hwpxTable(el);
        if (rows.length) blocks.push({ type: 'table', rows });
      } else if (name === 'pic') {
        const imgEl = descendants(el, 'img')[0];
        const ref = imgEl ? (imgEl.getAttribute('binaryItemIDRef') || imgEl.getAttribute('binaryItemIDREF') || imgEl.getAttribute('src') || '') : '';
        if (ref) {
          const found = images.get(ref);
          if (found) {
            blocks.push({ type: 'image', imageKey: found.key, alt: found.alt || ref });
          }
        }
      } else if (name === 't') {
        text += el.textContent || '';
      } else if (name === 'tab') {
        text += '\t';
      } else if (name === 'br') {
        text += '\n';
      } else if (name === 'container' || name === 'run' || name === 'subList' || name === 'p' || name === 'sec') {
        // run 안의 텍스트·개체만 수집; 중첩 표(p)는 순회하지 않음
        if (name !== 'p') walk(el);
        else walk(el);
      } else if (name === 'lineBreak') {
        text += '\n';
      } else {
        // 알 수 없는 인라인 래퍼는 계속 탐색 (tbl/pic 포함 가능)
        walk(el);
      }
    }
  }
  walk(pEl);
  return text;
}

function hwpxTable(tblEl) {
  const rows = [];
  for (const tr of descendants(tblEl, 'tr')) {
    // 중첩 표의 tr은 제외 (가장 가까운 tbl이 이 표인지 확인)
    let p = tr.parentElement;
    let belongs = true;
    while (p && p !== tblEl) {
      if (local(p) === 'tbl') { belongs = false; break; }
      p = p.parentElement;
    }
    if (!belongs) continue;
    const row = [];
    for (const tc of childEls(tr)) {
      if (local(tc) !== 'tc') continue;
      const ps = descendants(tc, 'p');
      const parts = [];
      for (const p of ps) {
        let txt = '';
        for (const t of descendants(p, 't')) txt += t.textContent || '';
        if (txt.trim() !== '') parts.push(txt);
      }
      row.push(parts.join('\n'));
    }
    if (row.length) rows.push(row);
  }
  return rows;
}

export function parseHwpx(bytes, ext = 'hwpx') {
  const zip = openSafeZip(bytes); // Zip-Bomb 선검사
  const sectionNames = Array.from(zip.map.values())
    .map((e) => normPath(e.name))
    .filter((n) => /^Contents\/section\d+\.xml$/i.test(n))
    .sort((a, b) => parseInt(a.match(/(\d+)\.xml$/i)[1], 10) - parseInt(b.match(/(\d+)\.xml$/i)[1], 10));
  if (!sectionNames.length) throw new AppError(CODES.CORRUPT, 'err.office.hwpxInvalid');
  const flags = scanOfficeFlags(zip, ext);

  // BinData 매핑 (content.hpf manifest)
  const manifest = new Map();
  if (zip.has('Contents/content.hpf')) {
    try {
      const hpf = safeXmlBytes(zip.readText('Contents/content.hpf'));
      for (const it of descendants(hpf, 'item')) {
        const id = it.getAttribute('id');
        const href = it.getAttribute('href');
        if (!id || !href) continue;
        const candidates = [normPath(href), normPath('Contents/' + href), normPath('Contents/BinData/' + href)];
        for (const c of candidates) {
          if (zip.has(c)) { manifest.set(id, c); break; }
        }
      }
    } catch (e) {
      if (e && e.code) throw e;
    }
  }
  const images = new Map();
  let hwpxImgSeq = 0;
  for (const [id, path] of manifest.entries()) {
    if (!/^Contents\/BinData\//i.test(path) && !/\.(png|jpe?g|gif|webp|bmp|svg)$/i.test(path)) continue;
    const data = zip.read(path);
    if (!data) continue;
    const info = inspectOfficeImage(data, path);
    if (info) images.set(id, { ...info, alt: path.split('/').pop(), key: `hwpx-img-${hwpxImgSeq++}` });
  }

  const blocks = [];
  let paragraphs = 0, tables = 0, imageCount = 0;
  const imageCounter = { n: 0 };
  for (const sn of sectionNames) {
    const xml = zip.readText(sn);
    if (!xml) continue;
    const doc = safeXmlBytes(xml); // DOCTYPE/ENTITY 차단
    const root = doc.documentElement;
    function walkTop(node) {
      for (const el of childEls(node)) {
        const name = local(el);
        if (name === 'p') {
          const localBlocks = [];
          const text = hwpxParagraphContent(el, localBlocks, images, imageCounter);
          if (text.trim() !== '') { blocks.push({ type: 'p', text }); paragraphs++; }
          for (const b of localBlocks) {
            blocks.push(b);
            if (b.type === 'table') tables++;
            else if (b.type === 'image') imageCount++;
          }
        } else if (name === 'tbl') {
          const rows = hwpxTable(el);
          if (rows.length) { blocks.push({ type: 'table', rows }); tables++; }
        } else if (name === 'sec' || name === 'body' || name === 'section') {
          walkTop(el);
        }
      }
    }
    walkTop(root);
    if (blocks.length > OFFICE_MAX_BLOCKS || paragraphs > OFFICE_MAX_PARAS) break;
  }
  if (!blocks.length) {
    // 표/텍스트가 없더라도 유효한 빈 문서일 수 있음. 단, 아무것도 못 찾으면 손상 안내
    const any = sectionNames.some((n) => (zip.readText(n) || '').includes('<'));
    if (!any) throw new AppError(CODES.CORRUPT, 'err.office.hwpxInvalid');
  }
  return {
    blocks,
    images: Array.from(images.entries()).map(([id, v]) => ({ key: v.key, bytes: v.bytes, mime: v.mime, width: v.width, height: v.height, activeSvg: v.activeSvg, alt: v.alt || id })),
    flags,
    hasMacros: false,
    activeBlocked: false,
    paragraphs,
    tables,
    imagesCount: imageCount,
  };
}

export const OFFICE_LIMITS = Object.freeze({ OFFICE_MAX_ROWS, OFFICE_MAX_COLS, OFFICE_MAX_PARAS, OFFICE_MAX_BLOCKS });
