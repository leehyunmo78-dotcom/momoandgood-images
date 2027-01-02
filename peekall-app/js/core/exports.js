// 바로뷰(PeekAll) — Phase 3.7 (v3.7.0) — 오프라인 저장/변환 엔진 (TXT · CSV · XLSX · PNG · JPEG · 전체 페이지)
// 100% 클라이언트: 이미 번들된 SheetJS(window.XLSX) · 브라우저 Canvas · DOMParser/XMLSerializer 만 사용.
// 신규 외부 라이브러리 0 · 외부 요청 0 (CSP connect-src 'none').
// 원본 파일은 절대 건드리지 않는다 — 모든 결과는 새 Blob 사본으로만 내려받는다.
// v3.7.0: PDF 전 페이지 TXT(상한 500쪽 · 같은 y 행을 x 순으로 병합) + 전체 페이지 흐름 캡처(A4 높이 분할 · 진행률/취소).
import { parseDelimited, serializeDelimited } from './csv.js';

export const EXPORT_LIMITS = Object.freeze({
  PDF_TEXT_MAX_PAGES: 500,            // PDF → TXT: 앞 500쪽까지 (안전 상한, 초과 시 파일 끝에 정직 안내)
  PDF_TEXT_MAX_CHARS: 2_000_000,      // PDF → TXT: 최대 200만 자
  PDF_IMAGE_MAX_PAGES: 300,            // PDF → PNG/JPEG 전체 페이지: 최대 300쪽 (초과 시 앞 300쪽만 · 정직 안내)
  IMAGE_EXPORT_MAX_PIXELS: 40_000_000, // 이미지 → PNG/JPEG: 최대 4,000만 화소 (초과 시 비율 유지 축소)
  PDF_IMAGE_MAX_PIXELS: 30_000_000,    // PDF 쪽 → PNG/JPEG: 최대 3,000만 화소
  DOM_CAPTURE_MAX_PIXELS: 24_000_000,  // DOCX·HWP·HWPX·PPTX 화면 → PNG/JPEG: 최대 2,400만 화소
  DOM_CAPTURE_SCALE: 2,                // 화면 캡처 배율(2배 — 글자가 선명)
  FLOW_CAPTURE_WIDTH: 794,             // 전체 페이지 흐름 캡처 폭(A4 96dpi = 794px)
  FLOW_SLICE_CSS_HEIGHT: 1123,         // 전체 페이지 흐름 캡처 A4 쪽 높이(1123px)마다 분할
  FLOW_MAX_SLICES: 120,                // 흐름 캡처 최대 쪽 수(안전 상한 — 넘으면 균등 분할)
  FLOW_CAPTURE_SCALE: 2,               // 흐름 캡처 배율(2배)
  JPEG_QUALITY: 0.92,                  // JPEG 품질 0.92
});

/* ============================== XLSX 변환 ============================== */

/** 엑셀 시트 이름 안전 정화: []:*?/\ 제거, 앞뒤 따옴표 제거, 31자 제한, 빈 이름 → Sheet1 */
export function sanitizeSheetName(raw) {
  let s = String(raw == null ? '' : raw).replace(/[\[\]:*?\/\\]/g, ' ').replace(/\s+/g, ' ').trim();
  s = s.replace(/^'+/, '').replace(/'+$/, '').trim();
  if (!s) s = 'Sheet1';
  if (s.length > 31) s = s.slice(0, 31).trim();
  return s || 'Sheet1';
}

/**
 * 수식 주입(formula injection) 방지 — `=`, `+`, `-`, `@`, 탭, 줄바꿈으로 시작하는 문자열은
 * 앞에 작은따옴표(')를 붙여 텍스트로만 저장한다. 일반 숫자(-123 등)는 그대로 둔다.
 */
export function neutralizeFormula(value) {
  const s = value == null ? '' : String(value);
  if (/^[=+\-@\t\r]/.test(s) && !/^-?\d+(?:\.\d+)?$/.test(s)) return `'${s}`;
  return s;
}

function xlsxLib() {
  const XLSX = (typeof window !== 'undefined' && window.XLSX) || null;
  if (!XLSX || !XLSX.utils || typeof XLSX.write !== 'function') throw new Error('xlsx-lib-missing');
  return XLSX;
}

/** 행 배열(문자열/숫자) → 깨끗한 .xlsx 바이트 (문자열 셀은 전부 텍스트 셀 t:'s' · 수식 셀 0) */
export function rowsToXlsxBytes(rows, sheetName = 'Sheet1') {
  const XLSX = xlsxLib();
  const aoa = [];
  for (const row of rows || []) {
    const out = [];
    for (const cell of row || []) {
      if (cell == null) { out.push(''); continue; }
      if (typeof cell === 'number' || typeof cell === 'boolean') { out.push(cell); continue; }
      out.push(neutralizeFormula(String(cell)));
    }
    aoa.push(out);
  }
  const ws = XLSX.utils.aoa_to_sheet(aoa, { cellDates: false });
  // 방어: 어떤 셀에도 수식(f)이 남지 않도록 문자열 셀을 텍스트 셀로 고정한다
  for (const addr of Object.keys(ws)) {
    if (addr.charAt(0) === '!') continue;
    const c = ws[addr];
    if (!c) continue;
    if (c.f) delete c.f;
    if (typeof c.v === 'string') c.t = 's';
  }
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, sanitizeSheetName(sheetName));
  const arr = XLSX.write(wb, { bookType: 'xlsx', type: 'array', compression: true });
  return new Uint8Array(arr);
}

/** CSV/TSV 텍스트 → 2차원 행 (RFC 4180 파서) */
export function delimitedToRows(text, delim = ',') {
  return parseDelimited(String(text == null ? '' : text), delim).rows;
}

/** XLSX 시트 행 → CSV 텍스트 (RFC 4180, UTF-8 BOM 포함 — 한글 엑셀 깨짐 방지, 수식 주입 방지) */
export function sheetRowsToCsvText(rows) {
  const safe = (rows || []).map((r) => (r || []).map((c) => neutralizeFormula(c == null ? '' : String(c))));
  const body = serializeDelimited(safe, ',');
  return '\uFEFF' + (body ? body + '\r\n' : '');
}

export function sheetRowsToCsvBytes(rows) {
  return new TextEncoder().encode(sheetRowsToCsvText(rows));
}

/**
 * XLSX/XLSM/XLS → 매크로(vbaProject.bin) 제거된 깨끗한 .xlsx 사본 바이트.
 * SheetJS 로 다시 읽을 때 bookVBA:false 로 VBA 프로젝트를 아예 싣지 않고, xlsx(xml)로 다시 쓴다.
 */
export function cleanXlsxCopy(bytes) {
  const XLSX = xlsxLib();
  const src = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  const wb = XLSX.read(src, { type: 'array', cellFormula: true, cellNF: true, cellDates: false, bookVBA: false, dense: false });
  if (wb && wb.vbaraw) { try { delete wb.vbaraw; } catch (_) { wb.vbaraw = undefined; } }
  if (wb && wb.Strings != null) { /* 외부 문자열 테이블은 xlsx 재작성에 포함되지 않음 */ }
  const out = XLSX.write(wb, { bookType: 'xlsx', type: 'array', compression: true, bookVBA: false });
  return new Uint8Array(out);
}

/* ============================== TXT (본문 글자 추출) ============================== */

/** DOM 안의 글자만 모으기 (<br>은 줄바꿈) */
function inlineTextOf(node) {
  let s = '';
  const kids = (node && node.childNodes) || [];
  for (let i = 0; i < kids.length; i++) {
    const ch = kids[i];
    if (ch.nodeType === 3) { s += ch.nodeValue || ''; continue; }
    if (ch.nodeType !== 1) continue;
    const tag = String(ch.tagName || '').toUpperCase();
    if (tag === 'BR') { s += '\n'; continue; }
    if (tag === 'TABLE' || tag === 'SCRIPT' || tag === 'STYLE') continue;
    s += inlineTextOf(ch);
  }
  return s;
}

function tableToLines(tableEl, out) {
  const rows = Array.from(tableEl.querySelectorAll('tr'));
  for (const tr of rows) {
    // 중첩 표의 tr 은 제외 (가장 가까운 table 이 이 표인지 확인)
    let p = tr.parentElement;
    let own = true;
    while (p && p !== tableEl) { if (String(p.tagName).toUpperCase() === 'TABLE') { own = false; break; } p = p.parentElement; }
    if (!own) continue;
    const cells = Array.from(tr.children).filter((c) => ['TH', 'TD'].includes(String(c.tagName).toUpperCase()));
    if (!cells.length) continue;
    out.push(cells.map((c) => inlineTextOf(c).replace(/\s*\n\s*/g, ' ').replace(/[ \t]+/g, ' ').trim()).join('\t'));
  }
}

/** 정화된 DOCX HTML(문단·표·목록) → 깔끔한 본문 텍스트 (표는 탭 구분 행) */
export function htmlToPlainTextBlocks(html) {
  const src = String(html == null ? '' : html);
  if (!src.trim()) return '';
  let doc;
  try { doc = new DOMParser().parseFromString('<body>' + src + '</body>', 'text/html'); } catch (_) { return ''; }
  if (!doc || !doc.body) return '';
  const out = [];
  const pushText = (s) => {
    for (const line of String(s).split('\n')) {
      out.push(line.replace(/\u00A0/g, ' ').replace(/[ \t]+$/g, ''));
    }
  };
  const BLOCK = ['P', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'LI', 'BLOCKQUOTE', 'PRE', 'FIGCAPTION'];
  const walk = (el) => {
    const kids = el.children || [];
    for (let i = 0; i < kids.length; i++) {
      const ch = kids[i];
      const tag = String(ch.tagName || '').toUpperCase();
      if (tag === 'TABLE') { tableToLines(ch, out); continue; }
      if (BLOCK.includes(tag)) { pushText(inlineTextOf(ch)); continue; }
      if (tag === 'SCRIPT' || tag === 'STYLE') continue;
      walk(ch);
    }
    const nodes = el.childNodes || [];
    for (let i = 0; i < nodes.length; i++) {
      const n = nodes[i];
      if (n.nodeType === 3 && String(n.nodeValue || '').trim()) pushText(n.nodeValue);
    }
  };
  walk(doc.body);
  return out.join('\n').replace(/\n{3,}/g, '\n\n').trim();
}

/** HWP / HWPX 블록({type:'p',text} · {type:'table',rows}) → 본문 텍스트 */
export function blocksToText(blocks) {
  const out = [];
  for (const b of blocks || []) {
    if (!b) continue;
    if (b.type === 'p') {
      for (const line of String(b.text == null ? '' : b.text).split('\n')) out.push(line.replace(/[ \t]+$/g, ''));
    } else if (b.type === 'table') {
      for (const row of b.rows || []) {
        out.push((row || []).map((c) => String(c == null ? '' : c).replace(/\s*\n\s*/g, ' ')).join('\t'));
      }
    }
  }
  return out.join('\n').replace(/\n{3,}/g, '\n\n').trim();
}

/** PPTX 슬라이드(제목·본문·표·발표자 노트) → 본문 텍스트 */
export function pptxToText(office, labels = {}) {
  const slides = (office && office.slides) || [];
  const slideWord = labels.slide || '슬라이드';
  const notesWord = labels.notes || '발표자 노트';
  const parts = [];
  for (const s of slides) {
    const lines = [];
    lines.push(`[${slideWord} ${s.num || ''}]`.replace(/\s+\]/g, ']'));
    if (s.title) lines.push(String(s.title));
    for (const p of s.paragraphs || []) {
      const prefix = p && p.bullet ? (p.level ? '  '.repeat(Math.min(4, p.level)) + '- ' : '- ') : (p && p.level ? '  '.repeat(Math.min(4, p.level)) : '');
      lines.push(prefix + String((p && p.text) || ''));
    }
    for (const rows of s.tables || []) {
      for (const row of rows || []) lines.push((row || []).map((c) => String(c == null ? '' : c).replace(/\s*\n\s*/g, ' ')).join('\t'));
    }
    if (s.notes) { lines.push(`(${notesWord}) ${String(s.notes).replace(/\n/g, ' ')}`); }
    parts.push(lines.join('\n'));
  }
  return parts.join('\n\n').trim();
}

/** XLSX 시트들 → 탭 구분 행 텍스트 (시트가 2개 이상이면 [시트이름] 머리줄) */
export function xlsxToText(office) {
  const sheets = (office && office.sheets) || [];
  const multi = sheets.length > 1;
  const parts = [];
  for (const sh of sheets) {
    const lines = [];
    if (multi) lines.push(`[${sh.name}]`);
    for (const row of sh.rows || []) {
      const cells = (row || []).map((c) => String(c == null ? '' : c).replace(/\s*\n\s*/g, ' '));
      // 꼬리 빈 칸은 탭 낭비를 막기 위해 정리
      while (cells.length && cells[cells.length - 1] === '') cells.pop();
      lines.push(cells.join('\t'));
    }
    parts.push(lines.join('\n'));
  }
  return parts.join('\n\n').trim();
}

/**
 * PDF 텍스트 아이템(pdf.js TextItem[]) → 줄바꿈 있는 본문 텍스트 (v3.7.0 개선)
 *  · 같은 y 좌표 행(|y1-y2| < 2.5)의 아이템을 x 좌표 오름차순으로 정렬해 "한 행 = 한 줄"로 병합한다.
 *  · 표처럼 칸 사이 간격이 넓은 곳(> 24pt)은 탭(\t)으로, 단어 사이(> 2.2pt)는 공백으로 잇는다.
 *  · 행은 위(큰 y) → 아래(작은 y) 순서(pdf.js 사용자 좌표계는 y가 위로 증가).
 *  · 빈 줄·연속 공백은 정리한다.
 */
export function pdfTextItemsToText(items) {
  const arr = Array.isArray(items) ? items : [];
  const ROW_TOL = 2.5;
  const rows = [];
  const loose = [];
  for (const it of arr) {
    if (!it || typeof it.str !== 'string' || it.str === '') continue;
    const tr = it.transform;
    const x = Array.isArray(tr) && tr.length >= 6 ? Number(tr[4]) : NaN;
    const y = Array.isArray(tr) && tr.length >= 6 ? Number(tr[5]) : NaN;
    if (!Number.isFinite(x) || !Number.isFinite(y)) { loose.push(String(it.str)); continue; }
    const w = Number(it.width) || 0;
    let row = null;
    for (const r of rows) { if (Math.abs(r.y - y) < ROW_TOL) { row = r; break; } }
    if (!row) { row = { y, items: [] }; rows.push(row); }
    row.items.push({ x, w, str: it.str });
  }
  rows.sort((a, b) => b.y - a.y);
  const lines = [];
  for (const row of rows) {
    row.items.sort((a, b) => a.x - b.x);
    let line = '';
    let prevEnd = null;
    for (const it of row.items) {
      const s = String(it.str).replace(/\u00A0/g, ' ');
      if (prevEnd != null) {
        const gap = it.x - prevEnd;
        if (gap > 24) line += '\t';
        else if (gap > 2.2) line += ' ';
      }
      line += s;
      prevEnd = it.x + it.w;
    }
    line = line.replace(/\t+/g, '\t').replace(/ +/g, ' ').replace(/[ \t]+$/g, '').replace(/^ +/g, '');
    if (line.trim()) lines.push(line);
  }
  for (const s of loose) {
    const v = String(s).replace(/\u00A0/g, ' ').replace(/ +/g, ' ').replace(/[ \t]+$/g, '').trim();
    if (v) lines.push(v);
  }
  return lines.join('\n').replace(/\n{3,}/g, '\n\n').trim();
}

/* ============================== 바이트 · Canvas 도우미 ============================== */

export function bytesToBase64(u8) {
  const bytes = u8 instanceof Uint8Array ? u8 : new Uint8Array(u8);
  let s = '';
  const CH = 0x8000;
  for (let i = 0; i < bytes.length; i += CH) s += String.fromCharCode.apply(null, bytes.subarray(i, i + CH));
  return btoa(s);
}

export function bytesToDataUrl(bytes, mime = 'application/octet-stream') {
  return `data:${mime || 'application/octet-stream'};base64,${bytesToBase64(bytes)}`;
}

export function canvasToBlob(canvas, mime, quality) {
  return new Promise((resolve) => {
    let done = false;
    const finish = (b) => { if (!done) { done = true; resolve(b); } };
    try {
      if (typeof canvas.toBlob === 'function') {
        canvas.toBlob((b) => finish(b), mime, quality);
        return;
      }
    } catch (_) { /* tainted canvas 등 → null 로 정직하게 실패 */ finish(null); return; }
    try {
      const dataUrl = canvas.toDataURL(mime, quality);
      const bin = atob(String(dataUrl).split(',')[1] || '');
      const out = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
      finish(new Blob([out], { type: mime }));
    } catch (_) { finish(null); }
  });
}

export function loadImageElement(url) {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = () => reject(new Error('img-decode-fail'));
    img.src = url;
  });
}

function fitPixels(w, h, maxPixels) {
  const W = Math.max(1, Math.round(w));
  const H = Math.max(1, Math.round(h));
  const area = W * H;
  if (!maxPixels || area <= maxPixels) return { w: W, h: H, scaled: false };
  const k = Math.sqrt(maxPixels / area);
  return { w: Math.max(1, Math.floor(W * k)), h: Math.max(1, Math.floor(H * k)), scaled: true };
}

/** drawFn(ctx, w, h) 로 캔버스를 채워 PNG/JPEG Blob 으로 (실패 시 null) */
export async function rasterToBlob(drawFn, w, h, format = 'png', maxPixels = 0, opts = {}) {
  const fit = fitPixels(w, h, maxPixels);
  const canvas = document.createElement('canvas');
  canvas.width = fit.w;
  canvas.height = fit.h;
  let ctx;
  try { ctx = canvas.getContext('2d'); } catch (_) { return null; }
  if (!ctx) return null;
  const fillWhite = opts.fillWhite !== false; // 기본 흰 바탕(문서·JPEG). PNG 이미지 변환만 false(투명 유지)
  if (fillWhite) { ctx.fillStyle = '#FFFFFF'; ctx.fillRect(0, 0, canvas.width, canvas.height); }
  try {
    drawFn(ctx, canvas.width, canvas.height);
  } catch (_) {
    canvas.width = 0; canvas.height = 0;
    return null;
  }
  const mime = format === 'jpeg' ? 'image/jpeg' : 'image/png';
  const quality = format === 'jpeg' ? EXPORT_LIMITS.JPEG_QUALITY : undefined;
  const blob = await canvasToBlob(canvas, mime, quality);
  canvas.width = 0; canvas.height = 0;
  return blob;
}

/** 이미지 문서(현재 그림) → PNG(투명 유지) / JPEG(품질 0.92 · 투명 배경 흰색) Blob */
export async function imageDocToBlob(doc, format = 'png') {
  const src = doc && doc.image && doc.image.url;
  if (!src) throw new Error('no-image');
  const img = await loadImageElement(src);
  let w = img.naturalWidth || (doc.image && doc.image.width) || 0;
  let h = img.naturalHeight || (doc.image && doc.image.height) || 0;
  if (!w || !h) {
    w = (doc.image && doc.image.width) || 1024;
    h = (doc.image && doc.image.height) || 1024;
  }
  const fmt = format === 'jpeg' ? 'jpeg' : 'png';
  const blob = await rasterToBlob((ctx, cw, ch) => {
    ctx.imageSmoothingEnabled = true;
    ctx.imageSmoothingQuality = 'high';
    ctx.drawImage(img, 0, 0, cw, ch);
  }, w, h, fmt, EXPORT_LIMITS.IMAGE_EXPORT_MAX_PIXELS, { fillWhite: fmt === 'jpeg' });
  if (!blob) throw new Error('canvas-tainted-or-failed');
  return { blob, width: Math.round(w), height: Math.round(h) };
}

/** PDF 현재 쪽 캔버스 → PNG / JPEG Blob */
export async function canvasElementToBlob(canvas, format = 'png') {
  if (!canvas) throw new Error('no-canvas');
  const mime = format === 'jpeg' ? 'image/jpeg' : 'image/png';
  const quality = format === 'jpeg' ? EXPORT_LIMITS.JPEG_QUALITY : undefined;
  let blob;
  try { blob = await canvasToBlob(canvas, mime, quality); } catch (_) { blob = null; }
  const dims = { width: canvas.width, height: canvas.height };
  canvas.width = 0; canvas.height = 0;
  if (!blob) throw new Error('canvas-export-failed');
  return { blob, width: dims.width, height: dims.height };
}

/* ============================== DOM 화면 캡처 (DOCX · HWP · HWPX · PPTX) ============================== */

let cachedCssText = null;

/** 현재 문서에 적용된 모든 CSS 규칙(같은 출처)을 한 번만 모아 둔다 — 오프라인 · fetch 없음(CSSOM) */
export function collectDocumentCssText() {
  if (cachedCssText) return cachedCssText;
  const parts = [];
  try {
    for (const ss of Array.from(document.styleSheets)) {
      try {
        for (const r of Array.from(ss.cssRules || [])) parts.push(r.cssText);
      } catch (_) { /* 접근 불가 스타일시트는 건너뜀 */ }
    }
  } catch (_) { /* noop */ }
  cachedCssText = parts.join('\n');
  return cachedCssText;
}

/** imgurl.js(bytes → data URL) 매핑: blob: 내장 이미지를 SVG 안에서도 그려지도록 data: 로 바꾼다 */
export function buildImageDataUrlMap(office) {
  const map = new Map();
  const images = (office && Array.isArray(office.images)) ? office.images : [];
  for (const im of images) {
    if (im && im.url && im.bytes) map.set(im.url, bytesToDataUrl(im.bytes, im.mime || 'image/png'));
  }
  return map;
}

/**
 * 현재 화면의 문서 DOM을 SVG foreignObject → Canvas → PNG/JPEG Blob 으로 저장한다.
 *  · 외부 리소스 0: CSS 는 CSSOM 에서, 이미지는 data: URL 로만 넣는다(blob: 은 map 으로 치환).
 *  · 캔버스가 오염(tainted)되면 toBlob 이 null → null 을 돌려주고 앱이 정직하게 실패 안내한다.
 * @param {HTMLElement} el 캡처할 요소
 * @param {{format?:'png'|'jpeg', scale?:number, width?:number, height?:number, wrapperClass?:string,
 *          wrapperTag?:string, clearTransform?:boolean, imageMap?:Map<string,string>, extraCss?:string,
 *          maxPixels?:number}} opts
 * @returns {Promise<{blob:Blob, width:number, height:number}|null>}
 */
export async function captureElementToBlob(el, opts = {}) {
  if (!el) return null;
  const format = opts.format === 'jpeg' ? 'jpeg' : 'png';
  const cssText = collectDocumentCssText();
  const width = Math.max(1, Math.ceil(opts.width || el.scrollWidth || el.getBoundingClientRect().width || 1));
  const height = Math.max(1, Math.ceil(opts.height || el.scrollHeight || el.getBoundingClientRect().height || 1));
  const clone = el.cloneNode(true);
  if (opts.clearTransform) {
    clone.style.transform = 'none';
    clone.style.position = 'static';
    if (opts.width) clone.style.width = `${width}px`;
  }
  // 내장 이미지(blob:) → data: 로 치환 (SVG-as-image 안에서는 외부/블롭 리소스를 불러오지 않는다)
  const map = opts.imageMap || null;
  const imgs = Array.from(clone.querySelectorAll('img'));
  for (const im of imgs) {
    const src = im.getAttribute('src') || '';
    if (map && map.has(src)) { im.setAttribute('src', map.get(src)); continue; }
    if (!/^data:image\/(png|jpeg|jpg|pjpeg|x-png|gif|webp|bmp|x-ms-bmp);base64,/i.test(src)) {
      // 안전하지 않거나 불러올 수 없는 그림은 비운다(깨진 아이콘 방지)
      im.removeAttribute('src');
      im.setAttribute('alt', '');
    }
  }
  // 마크다운/링크 밑줄 등 캡처에서 불필요한 포커스 표시 제거
  for (const f of Array.from(clone.querySelectorAll('[autofocus], [tabindex]'))) { f.removeAttribute('autofocus'); }

  const holder = document.createElement('div');
  holder.style.cssText = `margin:0;padding:0;background:#FFFFFF;width:${width}px;color:#111;`;
  const styleEl = document.createElement('style');
  styleEl.textContent = cssText + '\n' + (opts.extraCss || '');
  holder.append(styleEl);
  const wrap = document.createElement(opts.wrapperTag || 'div');
  wrap.className = (opts.wrapperClass || '') + ' print-capture-wrap';
  wrap.style.cssText = `width:${width}px;background:#FFFFFF;box-sizing:border-box;`;
  if (opts.wrapperInlineStyle) wrap.style.cssText += opts.wrapperInlineStyle;
  wrap.append(clone);
  holder.append(wrap);

  let xhtml;
  try { xhtml = new XMLSerializer().serializeToString(holder); } catch (_) { return null; }
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}">`
    + `<foreignObject x="0" y="0" width="${width}" height="${height}">${xhtml}</foreignObject></svg>`;
  let dataUrl;
  try { dataUrl = 'data:image/svg+xml;charset=utf-8;base64,' + bytesToBase64(new TextEncoder().encode(svg)); } catch (_) { return null; }
  let img;
  try { img = await loadImageElement(dataUrl); } catch (_) { return null; }

  // 2배 캡처 (글자 선명) — 면적 상한을 넘으면 배율을 낮춘다
  const maxPixels = opts.maxPixels || EXPORT_LIMITS.DOM_CAPTURE_MAX_PIXELS;
  let scale = Number(opts.scale) || EXPORT_LIMITS.DOM_CAPTURE_SCALE;
  const area = width * height * scale * scale;
  if (area > maxPixels) scale = Math.max(0.5, Math.sqrt(maxPixels / (width * height)));
  const outW = Math.max(1, Math.floor(width * scale));
  const outH = Math.max(1, Math.floor(height * scale));

  const canvas = document.createElement('canvas');
  canvas.width = outW;
  canvas.height = outH;
  let ctx;
  try { ctx = canvas.getContext('2d'); } catch (_) { return null; }
  if (!ctx) return null;
  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, outW, outH);
  try { ctx.drawImage(img, 0, 0, outW, outH); } catch (_) { canvas.width = 0; canvas.height = 0; return null; }
  const mime = format === 'jpeg' ? 'image/jpeg' : 'image/png';
  const quality = format === 'jpeg' ? EXPORT_LIMITS.JPEG_QUALITY : undefined;
  const blob = await canvasToBlob(canvas, mime, quality);
  canvas.width = 0; canvas.height = 0;
  if (!blob) return null;
  return { blob, width: outW, height: outH };
}

/* ============================== v3.7.0: 전체 페이지 흐름 캡처 (A4 높이 분할) ============================== */

/**
 * 전체 페이지 흐름 캡처용 스타일 — @media print 안에만 있던 print-* 규칙을 화면 캡처(SVG foreignObject)에서도 적용한다.
 * 라이트 고정 색(흰 바탕 · #111 글자) · 외부 URL 0.
 */
export const FLOW_CAPTURE_CSS = [
  '.export-flow, .export-flow * { box-sizing: border-box; }',
  '.export-flow { font-family: "Malgun Gothic", "맑은 고딕", "Noto Sans KR", sans-serif; color: #111111; background: #FFFFFF; }',
  '.export-flow .print-pre { margin: 0; white-space: pre-wrap; word-break: break-word; overflow-wrap: anywhere; font-family: ui-monospace, "Courier New", monospace; font-size: 10.5pt; line-height: 1.6; color: #111111; }',
  '.export-flow .print-table { width: 100%; border-collapse: collapse; font-size: 9pt; }',
  '.export-flow .print-table th, .export-flow .print-table td { border: 1px solid #999999; padding: 5px 7px; text-align: left; vertical-align: top; word-break: break-word; }',
  '.export-flow .print-table th { background: #F0F0F0; }',
  '.export-flow .print-table tr { page-break-inside: avoid; }',
  '.export-flow .print-cue { margin: 0 0 10pt; }',
  '.export-flow .print-cue-time { font-family: ui-monospace, monospace; font-size: 9pt; font-weight: 700; color: #333333; }',
  '.export-flow .print-cue-text { font-size: 11.5pt; line-height: 1.55; white-space: pre-wrap; }',
  '.export-flow .print-img { display: block; max-width: 100%; max-height: 250mm; margin: 0 auto; object-fit: contain; }',
  '.export-flow .print-list { margin: 0; padding-left: 18pt; font-size: 10pt; line-height: 1.6; }',
  '.export-flow .print-md { font-size: 11pt; line-height: 1.65; color: #111111; }',
  '.export-flow .print-md.md-preview { max-height: none !important; overflow: visible !important; padding: 0; }',
  '.export-flow .print-md h1, .export-flow .print-md h2, .export-flow .print-md h3 { color: #111111; }',
  '.export-flow .print-md pre { background: #F4F4F4; color: #111111; border: 1px solid #CCCCCC; }',
  '.export-flow .print-md code { color: #111111; }',
  '.export-flow .print-md a { color: #111111; text-decoration: underline; }',
  '.export-flow .print-md th { background: #F0F0F0; }',
  '.export-flow .print-md table { border-collapse: collapse; }',
  '.export-flow .print-md img { max-width: 100%; height: auto; }',
  '.export-flow .print-note { font-size: 9pt; color: #555555; margin-top: 12pt; }',
  '.export-flow .print-slide { margin: 0; }',
  '.export-flow .office-print-p { white-space: pre-wrap; overflow-wrap: anywhere; }',
].join('\n');

/**
 * 떨어져 있는(또는 화면 밖) 문서 노드를 폭 W 픽셀의 흐름 문서로 조판해 A4 높이(기본 1123px CSS)마다 잘라
 * PNG/JPEG Blob 배열로 돌려준다. (v3.7.0 — 전체 페이지 저장)
 *  · 100% 로컬: CSSOM 스타일 + data: 이미지 + SVG foreignObject → Canvas.
 *  · 긴 문서 안전장치: 쪽 수 상한(FLOW_MAX_SLICES)·쪽당 화소 상한(maxPixels) 안에서 배율을 자동 조절한다.
 *  · 진행률: onTotal(total, fullHeightCss) → onSlice(cur, total). 취소: isCancelled() → cancelled=true.
 * @param {HTMLElement} el 캡처할 내용 노드(문서에 붙어 있지 않아도 됨)
 * @param {{format?:'png'|'jpeg', width?:number, sliceHeightCss?:number, singlePage?:boolean,
 *          scale?:number, maxPixels?:number, paddingX?:number, paddingY?:number, imageMap?:Map<string,string>,
 *          extraCss?:string, onTotal?:Function, onSlice?:Function, isCancelled?:Function}} opts
 * @returns {Promise<{ok:boolean, blobs:Array<{blob:Blob,width:number,height:number}>, total:number, cancelled:boolean}>}
 */
export async function captureElementSlices(el, opts = {}) {
  const fail = (cancelled, blobs = [], total = 0) => ({ ok: false, blobs, total, cancelled: !!cancelled });
  if (!el) return fail(false);
  const format = opts.format === 'jpeg' ? 'jpeg' : 'png';
  const mime = format === 'jpeg' ? 'image/jpeg' : 'image/png';
  const quality = format === 'jpeg' ? EXPORT_LIMITS.JPEG_QUALITY : undefined;
  const W = Math.max(200, Math.min(2000, Math.round(opts.width || EXPORT_LIMITS.FLOW_CAPTURE_WIDTH)));
  const padV = opts.paddingY == null ? 34 : Math.max(0, Number(opts.paddingY) || 0);
  const padH = opts.paddingX == null ? 40 : Math.max(0, Number(opts.paddingX) || 0);
  const cssText = collectDocumentCssText();
  const clone = el.cloneNode(true);
  const map = opts.imageMap || null;
  for (const im of Array.from(clone.querySelectorAll('img'))) {
    const src = im.getAttribute('src') || '';
    if (map && map.has(src)) { im.setAttribute('src', map.get(src)); continue; }
    if (!/^data:image\/(png|jpeg|jpg|pjpeg|x-png|gif|webp|bmp|x-ms-bmp);base64,/i.test(src)) {
      im.removeAttribute('src');
      im.setAttribute('alt', '');
    }
  }
  const outer = document.createElement('div');
  outer.style.cssText = 'position:fixed;left:-10000px;top:0;visibility:hidden;pointer-events:none;z-index:-1;';
  const holder = document.createElement('div');
  holder.style.cssText = `width:${W}px;box-sizing:border-box;padding:${padV}px ${padH}px;background:#FFFFFF;color:#111111;`;
  const styleEl = document.createElement('style');
  styleEl.textContent = cssText + '\n' + FLOW_CAPTURE_CSS + '\n' + (opts.extraCss || '');
  holder.append(styleEl);
  const flowWrap = document.createElement('div');
  flowWrap.className = 'export-flow';
  flowWrap.append(clone);
  holder.append(flowWrap);
  outer.append(holder);
  document.body.append(outer);
  try {
    const fullH = Math.max(1, Math.ceil(holder.getBoundingClientRect().height));
    let sliceH = opts.singlePage ? fullH : Math.max(200, Math.round(opts.sliceHeightCss || EXPORT_LIMITS.FLOW_SLICE_CSS_HEIGHT));
    let total = opts.singlePage ? 1 : Math.max(1, Math.ceil(fullH / sliceH));
    if (opts.singlePage) sliceH = fullH;
    else if (total > EXPORT_LIMITS.FLOW_MAX_SLICES) {
      total = EXPORT_LIMITS.FLOW_MAX_SLICES;
      sliceH = Math.ceil(fullH / total);
    }
    let scale = Number(opts.scale) || EXPORT_LIMITS.FLOW_CAPTURE_SCALE;
    const maxPixels = opts.maxPixels || EXPORT_LIMITS.DOM_CAPTURE_MAX_PIXELS;
    if (W * sliceH * scale * scale > maxPixels) scale = Math.max(0.5, Math.sqrt(maxPixels / (W * sliceH)));
    const outW = Math.max(1, Math.floor(W * scale));
    if (typeof opts.onTotal === 'function') { try { opts.onTotal(total, fullH); } catch (_) { /* noop */ } }
    let xhtml;
    try { xhtml = new XMLSerializer().serializeToString(holder); } catch (_) { return fail(false, [], total); }
    const blobs = [];
    for (let i = 0; i < total; i++) {
      if (typeof opts.isCancelled === 'function' && opts.isCancelled()) return fail(true, blobs, total);
      const y = i * sliceH;
      const sh = Math.min(sliceH, fullH - y);
      if (sh <= 0) break;
      const outH = Math.max(1, Math.floor(sh * scale));
      const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${outW}" height="${outH}" viewBox="0 ${y} ${W} ${sh}"><foreignObject x="0" y="0" width="${W}" height="${fullH}">${xhtml}</foreignObject></svg>`;
      let dataUrl;
      try { dataUrl = 'data:image/svg+xml;charset=utf-8;base64,' + bytesToBase64(new TextEncoder().encode(svg)); } catch (_) { return fail(false, blobs, total); }
      let img;
      try { img = await loadImageElement(dataUrl); } catch (_) { return fail(false, blobs, total); }
      const canvas = document.createElement('canvas');
      canvas.width = outW;
      canvas.height = outH;
      let ctx = null;
      try { ctx = canvas.getContext('2d'); } catch (_) { ctx = null; }
      if (!ctx) { canvas.width = 0; canvas.height = 0; return fail(false, blobs, total); }
      ctx.fillStyle = '#FFFFFF';
      ctx.fillRect(0, 0, outW, outH);
      try { ctx.drawImage(img, 0, 0, outW, outH); } catch (_) { canvas.width = 0; canvas.height = 0; return fail(false, blobs, total); }
      const blob = await canvasToBlob(canvas, mime, quality);
      canvas.width = 0;
      canvas.height = 0;
      if (!blob) return fail(false, blobs, total);
      blobs.push({ blob, width: outW, height: outH });
      if (typeof opts.onSlice === 'function') { try { opts.onSlice(i + 1, total); } catch (_) { /* noop */ } }
    }
    return { ok: true, blobs, total, cancelled: false };
  } finally {
    try { outer.remove(); } catch (_) { /* noop */ }
  }
}

/* ============================== 파일 이름 도우미 ============================== */

export function safeFileBaseName(name) {
  return String(name == null ? '' : name).replace(/\.[A-Za-z0-9]{1,8}$/, '').replace(/[\\/:*?"<>|\u0000-\u001F]/g, '_').trim().slice(0, 100) || 'document';
}

export function safeSheetFilePart(name) {
  return String(name == null ? '' : name).replace(/[\\/:*?"<>|\u0000-\u001F]/g, '_').trim().slice(0, 40) || 'sheet';
}
