// ============================================================================
// 바로뷰(PeekAll) — 오프라인 만능 문서뷰어 Phase 1 · 앱 UI 컨트롤러
// 100% 클라이언트 처리: 파일은 서버로 전송되지 않습니다 (CSP connect-src 'none').
// ============================================================================
import { createI18n, detectLang, saveLang } from './i18n.js';
import { SAMPLES, sampleBytes } from './samples.js';
import { AppError, CODES, toAppError } from './core/errors.js';
import { LIMITS } from './core/limits.js';
import { el, renderTokens, formatBytes, extOf, baseNameOf } from './core/dom.js';
import { ENCODINGS, detectEncoding, decodeBytes, encodeText, looksLikeMojibake } from './core/encoding.js';
import { parseDelimited, padRows } from './core/csv.js';
import { parseSubtitles, serializeSrt, serializeVtt, stripCueTags, formatTimestamp, parseTimestamp, cuesToPlainText } from './core/srt.js';
import {
  formatJson, tokenizeJson, parseXml, prettyXml, tokenizeMarkup, tokenizeYaml,
  yamlBasicCheck, findDoctypeOrEntity, jsonToCsv,
} from './core/textformat.js';
import { renderMarkdown, sanitizeHtmlFragment, mdToPlainText, htmlToPlainText } from './core/markdown.js';
import { zipSync } from '../vendor/fflate/fflate.esm.js';
import { classify, mimeForExt, TEXT_EXT_KIND } from './core/filetype.js';
import { parseZipDirectory, extractEntry, zipEntryViewKind, zipRatio } from './core/zip.js';
import { readImageSize, readSvgSize, inspectSvg } from './core/imageinfo.js';
import { conversionsFor, runConversion } from './core/convert.js';
import { PdfSession } from './core/pdfviewer.js';
import { parseDocx, parseXlsx, parsePptx, parseHwpx } from './core/office.js';
import { parseHwp } from './core/hwp.js';
import { buildHwpLayout, HWPUNIT_PER_PT } from './core/hwplayout.js';
import { renderDocxPage } from './core/docxpage.js';
import { LICENSES, THIRD_PARTY_COMPONENTS } from './licenses.js';
import {
  EXPORT_LIMITS, sanitizeSheetName, rowsToXlsxBytes, delimitedToRows, sheetRowsToCsvBytes, cleanXlsxCopy,
  htmlToPlainTextBlocks, blocksToText, pptxToText, xlsxToText, imageDocToBlob, canvasElementToBlob,
  buildImageDataUrlMap, captureElementToBlob, captureElementSlices, bytesToDataUrl, safeFileBaseName, safeSheetFilePart,
} from './core/exports.js';

/* ============================== i18n ============================== */
let lang = detectLang();
const i18n = createI18n(lang);
const t = (key, params) => i18n.t(key, params);

/* ============================== 아이콘 ============================== */
const ICON_DEFS = {
  upload: [['path', 'M12 16V4'], ['path', 'M7 9l5-5 5 5'], ['path', 'M4 20h16']],
  globe: [['circle', 12, 12, 9], ['path', 'M3 12h18'], ['path', 'M12 3c3 3.5 3 14 0 18'], ['path', 'M12 3c-3 3.5-3 14 0 18']],
  info: [['circle', 12, 12, 9], ['path', 'M12 11v5'], ['path', 'M12 7.5h.01']],
  sun: [['circle', 12, 12, 4], ['path', 'M12 2v2'], ['path', 'M12 20v2'], ['path', 'M4.9 4.9l1.4 1.4'], ['path', 'M17.7 17.7l1.4 1.4'], ['path', 'M2 12h2'], ['path', 'M20 12h2'], ['path', 'M4.9 19.1l1.4-1.4'], ['path', 'M17.7 6.3l1.4-1.4']],
  moon: [['path', 'M20 14.5A8 8 0 0 1 9.5 4 8 8 0 1 0 20 14.5z']],
  monitor: [['rect', 3, 4, 18, 12, 2], ['path', 'M9 20h6'], ['path', 'M12 16v4']],
  arrowLeft: [['path', 'M19 12H5'], ['path', 'M11 6l-6 6 6 6']],
  download: [['path', 'M12 4v12'], ['path', 'M7 11l5 5 5-5'], ['path', 'M4 20h16']],
  pen: [['path', 'M4 20l4-1L19 8l-3-3L5 16z'], ['path', 'M14 6l3 3']],
  eye: [['path', 'M2 12s4-7 10-7 10 7 10 7-4 7-10 7S2 12 2 12z'], ['circle', 12, 12, 3]],
  x: [['path', 'M6 6l12 12'], ['path', 'M18 6L6 18']],
  search: [['circle', 11, 11, 6], ['path', 'M20 20l-4-4']],
  plus: [['path', 'M12 5v14'], ['path', 'M5 12h14']],
  minus: [['path', 'M5 12h14']],
  fit: [['path', 'M4 9V4h5'], ['path', 'M20 9V4h-5'], ['path', 'M4 15v5h5'], ['path', 'M20 15v5h-5']],
  chevronLeft: [['path', 'M15 6l-6 6 6 6']],
  chevronRight: [['path', 'M9 6l6 6-6 6']],
  save: [['path', 'M5 3h11l3 3v15H5z'], ['path', 'M8 3v6h7V3'], ['path', 'M8 14h8v7H8z']],
  check: [['path', 'M4 12l5 5L20 7']],
  alert: [['path', 'M12 3l10 18H2z'], ['path', 'M12 9v5'], ['path', 'M12 17.5h.01']],
  lock: [['rect', 5, 11, 14, 10, 2], ['path', 'M8 11V8a4 4 0 0 1 8 0v3']],
  printer: [['path', 'M7 8V3h10v5'], ['path', 'M5 8h14a2 2 0 0 1 2 2v7h-4v4H7v-4H3v-7a2 2 0 0 1 2-2z'], ['path', 'M7 15h10']],
  swap: [['path', 'M4 8h13'], ['path', 'M13 4l4 4-4 4'], ['path', 'M20 16H7'], ['path', 'M11 12l-4 4 4 4']],
  fileText: [['path', 'M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z'], ['path', 'M14 3v5h5'], ['path', 'M9 13h6'], ['path', 'M9 17h4']],
  file: [['path', 'M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z'], ['path', 'M14 3v5h5']],
  table: [['rect', 4, 4, 16, 16, 2], ['path', 'M4 10h16'], ['path', 'M4 14.5h16'], ['path', 'M10 4v16']],
  caption: [['path', 'M4 5h16v12H9l-5 3z'], ['path', 'M8 9.5h8'], ['path', 'M8 13h5']],
  hash: [['path', 'M5 9h14'], ['path', 'M5 15h14'], ['path', 'M10 4l-2 16'], ['path', 'M16 4l-2 16']],
  braces: [['path', 'M9 4c-2 0-3 1-3 3v2c0 1-.8 2-2 2 1.2 0 2 1 2 2v2c0 2 1 3 3 3'], ['path', 'M15 4c2 0 3 1 3 3v2c0 1 .8 2 2 2-1.2 0-2 1-2 2v2c0 2-1 3-3 3']],
  archive: [['rect', 4, 7, 16, 13, 2], ['path', 'M4 7l2-3h12l2 3'], ['path', 'M10 11h4'], ['path', 'M10 15h4']],
  folder: [['path', 'M3 7a2 2 0 0 1 2-2h5l2 2h7a2 2 0 0 1 2 2v9a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z']],
  image: [['rect', 4, 5, 16, 14, 2], ['circle', 8.5, 9.5, 1.5], ['path', 'M4 17l5-5 4 4 3-3 4 4']],
  sliders: [['path', 'M4 7h10'], ['path', 'M18 7h2'], ['circle', 16, 7, 2], ['path', 'M4 17h2'], ['path', 'M10 17h10'], ['circle', 8, 17, 2]],
  shield: [['path', 'M12 3l7 3v5c0 4.4-2.9 8.2-7 10-4.1-1.8-7-5.6-7-10V6z'], ['path', 'M9 12l2 2 4-4.5']],
  sheet: [['rect', 4, 3.5, 16, 17, 2], ['path', 'M4 8.5h16'], ['path', 'M9 8.5v12'], ['path', 'M9 13h11'], ['path', 'M9 17h11']],
};

function icon(name, size = 20) {
  const NS = 'http://www.w3.org/2000/svg';
  const svg = document.createElementNS(NS, 'svg');
  svg.setAttribute('viewBox', '0 0 24 24');
  svg.setAttribute('width', String(size));
  svg.setAttribute('height', String(size));
  svg.setAttribute('fill', 'none');
  svg.setAttribute('stroke', 'currentColor');
  svg.setAttribute('stroke-width', '2');
  svg.setAttribute('stroke-linecap', 'round');
  svg.setAttribute('stroke-linejoin', 'round');
  svg.setAttribute('aria-hidden', 'true');
  svg.setAttribute('focusable', 'false');
  for (const def of (ICON_DEFS[name] || ICON_DEFS.file)) {
    let node;
    if (def[0] === 'circle') {
      node = document.createElementNS(NS, 'circle');
      node.setAttribute('cx', String(def[1]));
      node.setAttribute('cy', String(def[2]));
      node.setAttribute('r', String(def[3]));
    } else if (def[0] === 'rect') {
      node = document.createElementNS(NS, 'rect');
      node.setAttribute('x', String(def[1]));
      node.setAttribute('y', String(def[2]));
      node.setAttribute('width', String(def[3]));
      node.setAttribute('height', String(def[4]));
      if (def[5] != null) node.setAttribute('rx', String(def[5]));
    } else {
      node = document.createElementNS(NS, 'path');
      node.setAttribute('d', def[1]);
    }
    svg.append(node);
  }
  return svg;
}

/* ============================== 상태 ============================== */
const RECENT_KEY = 'peekall.recent';
const THEME_KEY = 'peekall.theme';
// v3.7.0: 화면 밝기는 '낮(light)' ↔ '밤(dark)' 2단 토글만 — 시스템(자동) 상태 제거
const THEMES = ['light', 'dark'];
const MAX_TABLE_ROWS_STEP = 300;
const ZIP_PREVIEW_TEXT_LIMIT = 5 * 1024 * 1024;

const state = {
  view: 'home',
  doc: null,
  recent: [],
  theme: 'light',
};
let sessionSeq = 0;
const blobUrls = new Set();

const $ = (id) => document.getElementById(id);

function makeBlobUrl(blob) {
  const u = URL.createObjectURL(blob);
  blobUrls.add(u);
  return u;
}
function revokeBlobUrls() {
  for (const u of blobUrls) { try { URL.revokeObjectURL(u); } catch (_) { /* noop */ } }
  blobUrls.clear();
}

function isTextKind(kind) {
  return Object.prototype.hasOwnProperty.call(TEXT_EXT_KIND, kind) || ['txt', 'log', 'ini', 'cfg', 'md', 'csv', 'tsv', 'srt', 'vtt', 'json', 'xml', 'yaml', 'html'].includes(kind);
}

/* ============================== 공용 UI 도우미 ============================== */
function toast(msg) {
  const node = $('toast');
  if (!node) return;
  node.textContent = msg;
  node.hidden = false;
  // 강제 리플로우 후 show (전환 애니메이션)
  void node.offsetWidth;
  node.classList.add('show');
  clearTimeout(toast._t);
  toast._t = setTimeout(() => {
    node.classList.remove('show');
    clearTimeout(toast._t2);
    toast._t2 = setTimeout(() => { node.hidden = true; }, 240);
  }, 3000);
}

function banner(text, kind = 'warn') {
  const iconName = kind === 'info' ? 'info' : kind === 'ok' ? 'check' : kind === 'danger' ? 'alert' : 'alert';
  return el('div', { class: `banner ${kind}`, attrs: { role: 'note' } }, icon(iconName, 17), el('span', { text }));
}

function badge(text, kind = '', iconName = null) {
  return el('span', { class: `badge ${kind}` }, ...(iconName ? [icon(iconName, 14)] : []), el('span', { text }));
}

function encShort(id) {
  const e = ENCODINGS.find((x) => x.id === id);
  return e ? e.short : String(id || '').toUpperCase();
}

function docWarnBanner(doc) {
  if (!doc.warn) return null;
  const key = doc.warn === 'magic-mismatch' ? 'warn.magic-mismatch' : doc.warn === 'unknown-ext' ? 'warn.unknown-ext' : 'warn.no-ext';
  return banner(t(key, { ext: doc.ext || '' }), 'warn');
}

function appendHighlighted(parent, text, query) {
  const s = String(text == null ? '' : text);
  if (!query) { parent.textContent = s; return; }
  const q = query.toLowerCase();
  const low = s.toLowerCase();
  let i = 0;
  while (i < s.length) {
    const found = low.indexOf(q, i);
    if (found < 0) { parent.append(document.createTextNode(s.slice(i))); break; }
    if (found > i) parent.append(document.createTextNode(s.slice(i, found)));
    const mark = document.createElement('mark');
    mark.textContent = s.slice(found, found + q.length);
    parent.append(mark);
    i = found + q.length;
  }
}

function formatDosDate(d) {
  try {
    const pad = (v) => String(v).padStart(2, '0');
    return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
  } catch (_) { return ''; }
}

function formatDuration(ms) {
  if (!Number.isFinite(ms) || ms < 0) ms = 0;
  const total = Math.round(ms / 1000);
  const m = Math.floor(total / 60);
  const s = total % 60;
  return `${String(m).padStart(2, '0')}:${String(s).padStart(2, '0')}`;
}

/** 내부 링크(미리보기) 클릭 처리: http(s)·mailto만 '확인 후' 새 탭으로, 나머지는 차단 */
function attachLinkHandler(container) {
  container.addEventListener('click', (e) => {
    const a = e.target && e.target.closest ? e.target.closest('a') : null;
    if (!a) return;
    e.preventDefault();
    const href = a.getAttribute('href') || '';
    if (/^https?:\/\//i.test(href)) {
      if (window.confirm(t('toastLinkConfirm', { url: href }))) {
        window.open(href, '_blank', 'noopener,noreferrer');
      }
    } else if (/^mailto:/i.test(href)) {
      if (window.confirm(t('toastLinkConfirm', { url: href }))) window.location.href = href;
    } else if (href.startsWith('#')) {
      const id = decodeURIComponent(href.slice(1));
      const target = id ? container.querySelector(`[id="${CSS.escape(id)}"]`) : null;
      if (target) target.scrollIntoView({ behavior: 'smooth', block: 'start' });
    } else {
      toast(t('toastLinkBlocked'));
    }
  });
}

/* ============================== 테마 ============================== */
const mqlDark = window.matchMedia('(prefers-color-scheme: dark)');

function currentTheme() {
  return state.theme === 'dark' ? 'dark' : 'light';
}

/** v3.7.0: 저장된 밝기값 정규화 — 'light'/'dark'만 유지, 옛 'auto'/'system'은 현재 시스템 밝기 기준 낮/밤으로 바꾼다 */
function normalizeTheme(raw) {
  if (raw === 'light' || raw === 'dark') return raw;
  const t0 = (mqlDark && mqlDark.matches) ? 'dark' : 'light';
  if (raw === 'auto' || raw === 'system') { try { localStorage.setItem(THEME_KEY, t0); } catch (_) { /* noop */ } }
  return t0;
}

function applyTheme() {
  document.documentElement.dataset.theme = currentTheme();
  updateThemeButton();
}

function updateThemeButton() {
  const dark = state.theme === 'dark';
  const slot = $('themeIconSlot');
  if (slot) slot.replaceChildren(icon(dark ? 'moon' : 'sun', 18));
  const lbl = $('themeLabel');
  if (lbl) lbl.textContent = t(dark ? 'themeDark' : 'themeLight');
  const btn = $('btnTheme');
  if (btn) btn.setAttribute('aria-pressed', dark ? 'true' : 'false');
}

function cycleTheme() {
  state.theme = state.theme === 'dark' ? 'light' : 'dark';
  try { localStorage.setItem(THEME_KEY, state.theme); } catch (_) { /* noop */ }
  applyTheme();
}

/* ============================== 언어 ============================== */
function applyTranslations() {
  document.querySelectorAll('[data-i18n]').forEach((node) => {
    node.textContent = t(node.dataset.i18n);
  });
  const setAria = (id, key) => { const n = $(id); if (n) n.setAttribute('aria-label', t(key)); };
  setAria('btnLang', 'langSwitchAria');
  setAria('btnTheme', 'themeAria');
  const langLabel = $('langLabel');
  if (langLabel) langLabel.textContent = t('langLabel');
  const mascot = $('heroMascot');
  if (mascot) mascot.setAttribute('aria-label', t('mascotAlt'));
  updateThemeButton();
}

function setLang(next) {
  lang = next;
  i18n.setLang(lang);
  saveLang(lang);
  document.documentElement.lang = lang;
  document.title = t('docTitle');
  applyTranslations();
  renderSampleGrid();
  renderRecent();
  if (state.view === 'viewer') {
    if (state.doc) renderViewer();
    else if (state.error) renderErrorView(state.error);
  }
}

/* ============================== 홈 ============================== */
const SAMPLE_ICON = { txt: 'fileText', csv: 'table', srt: 'caption', md: 'hash', json: 'braces', zip: 'archive' };
const FORMAT_CHIPS = ['TXT', 'LOG', 'INI', 'CFG', 'MD', 'CSV · TSV', 'SRT · VTT', 'JSON', 'XML', 'YAML', 'HTML', 'JPG · PNG · WEBP · GIF · BMP · SVG', 'PDF · AI', 'ZIP', 'DOCX · DOCM', 'XLSX · XLS · XLSM', 'PPTX · PPTM', 'HWPX · HWP'];

function renderSampleGrid() {
  const grid = $('sampleGrid');
  if (!grid) return;
  grid.replaceChildren();
  for (const s of SAMPLES) {
    const btn = el('button', {
      class: 'sample-btn',
      attrs: { type: 'button', 'data-sample': s.id },
      on: { click: () => openSample(s) },
    },
      el('span', { class: `sample-icon tint-${s.id}` }, icon(SAMPLE_ICON[s.id] || 'file', 22)),
      el('span', { class: 'sample-text' },
        el('span', { class: 'sample-title', text: t(`sample.${s.id}.title`) }),
        el('span', { class: 'sample-sub', text: t(`sample.${s.id}.sub`) })
      )
    );
    grid.append(btn);
  }
}

function renderFmtChips() {
  const box = $('fmtChips');
  if (!box) return;
  box.replaceChildren(...FORMAT_CHIPS.map((f) => el('span', { class: 'fmt-chip', text: f })));
}

function loadRecent() {
  try {
    const arr = JSON.parse(localStorage.getItem(RECENT_KEY) || '[]');
    return Array.isArray(arr) ? arr.filter((r) => r && typeof r.name === 'string') : [];
  } catch (_) { return []; }
}

function pushRecent(doc) {
  try {
    const item = { name: doc.name, size: doc.size, ext: doc.ext || '', kind: doc.kind || '', ts: Date.now() };
    const list = loadRecent().filter((r) => !(r.name === item.name && r.size === item.size));
    list.unshift(item);
    const trimmed = list.slice(0, 8);
    localStorage.setItem(RECENT_KEY, JSON.stringify(trimmed));
    state.recent = trimmed;
  } catch (_) { /* 저장소를 못 쓰는 환경도 정상 동작 */ }
}

function renderRecent() {
  const list = $('recentList');
  if (!list) return;
  list.replaceChildren();
  if (!state.recent.length) {
    list.append(el('li', { class: 'recent-empty', text: t('recentEmpty') }));
    return;
  }
  for (const r of state.recent) {
    const extTxt = String(r.ext || r.kind || 'file').slice(0, 4).toUpperCase() || 'FILE';
    const when = formatDosDate(new Date(r.ts || Date.now()));
    const meta = [formatBytes(r.size || 0), extTxt, when].filter(Boolean).join(' · ');
    list.append(el('li', { class: 'recent-item' },
      el('span', { class: 'recent-badge', text: extTxt }),
      el('span', { class: 'recent-info' },
        el('span', { class: 'recent-name', text: r.name }),
        el('span', { class: 'recent-meta', text: meta })
      )
    ));
  }
}

/* ============================== 파일 열기 ============================== */
async function handlePickedFile(file) {
  if (!file) return;
  try {
    if (file.size > LIMITS.MAX_FILE_BYTES) throw new AppError(CODES.HUGE, 'err.DVE-101');
    const buf = await file.arrayBuffer();
    await openBytes({ name: file.name || 'file', bytes: new Uint8Array(buf) });
  } catch (e) {
    showErrorView(toAppError(e));
  }
}

async function openSample(sample) {
  try {
    const bytes = sampleBytes(sample);
    const name = (sample.name && (sample.name[lang] || sample.name.ko)) || `sample.${sample.ext}`;
    await openBytes({ name, bytes });
  } catch (e) {
    showErrorView(toAppError(e));
  }
}

function pdfMagicOk(bytes) {
  const n = Math.min(bytes.length, 1024);
  for (let i = 0; i + 4 < n; i++) {
    if (bytes[i] === 0x25 && bytes[i + 1] === 0x50 && bytes[i + 2] === 0x44 && bytes[i + 3] === 0x46 && bytes[i + 4] === 0x2D) return true; // %PDF-
  }
  return false;
}

async function openBytes({ name, bytes }) {
  closeDoc();
  state.error = null;
  const cls = classify(name, bytes);

  if (cls.kind === 'unsupported') {
    if (cls.ext === 'ai') throw new AppError(CODES.PHASE2, 'err.aiNoPdf');
    throw new AppError(CODES.PHASE2, 'err.DVE-105', { ext: '.' + cls.ext, plan: t('plan.' + cls.plan) });
  }

  const doc = {
    sid: ++sessionSeq,
    name,
    size: bytes.length,
    bytes,
    kind: cls.kind,
    ext: cls.ext,
    subtype: cls.subtype || null,
    warn: cls.warn || null,
    encoding: null,
    encodingAuto: true,
    bom: null,
    detected: null,
    decodeErrors: 0,
    text: null,
    originalText: null,
    edited: false,
    cues: null,
    subFailed: false,
    subWarnings: [],
    htmlInfo: null,
    svgInfo: null,
    image: null,
    zip: null,
    pdfSess: null,
    pdfPage: 1,
    pdfTotal: 0,
    office: null,
    ai: cls.ext === 'ai',
  };
  doc.ui = { mode: 'read', htmlTab: 'code', search: '', sortCol: -1, sortDir: 1, showRows: MAX_TABLE_ROWS_STEP, zoom: 1, imgPan: { x: 0, y: 0 }, zipPreview: null, activeSheet: 0, docxTab: 'page', hwpTab: 'page', docxFallback: false, noteOpen: false, exportRange: 'all' }; // v3.4: noteOpen — 하단 안내문 기본 접힘(false), 상태바 [안내 ▾]/[접기 ▴] 알약으로만 펼침 · v3.7: exportRange — 내보내기 범위 기본값 'all'(전체 페이지)
  doc._docxPage = null;
  doc._hwpPages = null;
  doc.prvUrl = null;

  if (isTextKind(cls.kind)) {
    if (bytes.length > LIMITS.TEXT_MAX_BYTES) throw new AppError(CODES.HUGE, 'err.DVE-101');
    const det = detectEncoding(bytes);
    const enc = det.encoding;
    const dec = decodeBytes(bytes, enc);
    doc.encoding = enc;
    doc.originalEncoding = enc;
    doc.bom = det.bom;
    doc.detected = det;
    doc.decodeErrors = dec.replacements;
    doc.text = dec.text;
    doc.originalText = dec.text;
    if (doc.kind === 'xml' && findDoctypeOrEntity(dec.text).found) throw new AppError(CODES.UNSAFE, 'err.doctype');
    if (doc.kind === 'srt' || doc.kind === 'vtt') parseSubtitleState(doc, doc.kind);
    if (doc.kind === 'html') doc.htmlInfo = scanHtmlActive(dec.text);
  } else if (doc.kind === 'image') {
    let info = null;
    if (doc.subtype === 'svg') {
      const svgText = new TextDecoder('utf-8').decode(bytes);
      if (findDoctypeOrEntity(svgText).found) throw new AppError(CODES.UNSAFE, 'err.doctype');
      doc.svgInfo = inspectSvg(svgText);
      info = readSvgSize(svgText);
    } else {
      info = readImageSize(bytes, doc.subtype);
    }
    if (info && info.width && info.height && info.width * info.height > LIMITS.MAX_IMAGE_PIXELS) {
      throw new AppError(CODES.HUGE, 'err.DVE-101');
    }
    doc.image = {
      width: info ? info.width : null,
      height: info ? info.height : null,
      url: makeBlobUrl(new Blob([bytes], { type: imageMime(doc.subtype, doc.ext) })),
    };
  } else if (doc.kind === 'pdf') {
    if (!pdfMagicOk(bytes)) {
      if (doc.ext === 'ai') throw new AppError(CODES.PHASE2, 'err.aiNoPdf');
      throw new AppError(CODES.CORRUPT, 'pdf.invalid');
    }
  } else if (doc.kind === 'zip') {
    doc.zip = parseZipDirectory(bytes);
  } else if (doc.kind === 'docx') {
    doc.office = await parseDocx(bytes, doc.ext);
  } else if (doc.kind === 'xlsx') {
    doc.office = parseXlsx(bytes, doc.ext);
  } else if (doc.kind === 'pptx') {
    doc.office = parsePptx(bytes, doc.ext);
  } else if (doc.kind === 'hwpx') {
    doc.office = parseHwpx(bytes, doc.ext);
  } else if (doc.kind === 'hwp') {
    doc.office = parseHwp(bytes);
    // Phase 3: A4 페이지 레이아웃 모델 (DocInfo 문자·문단 모양, 표, BinData 그림, PrvImage)
    try { doc.hwpLayout = buildHwpLayout(bytes); } catch (_) { doc.hwpLayout = null; }
    if (doc.hwpLayout && doc.hwpLayout.images && doc.hwpLayout.images.length && Array.isArray(doc.office.images)) {
      doc.office.images.push(...doc.hwpLayout.images);
    }
    if (doc.hwpLayout && doc.hwpLayout.images && doc.hwpLayout.images.length) doc.office.imagesCount = doc.hwpLayout.images.length;
    if (doc.hwpLayout && doc.hwpLayout.prvImage && doc.hwpLayout.prvImage.bytes) {
      doc.prvUrl = makeBlobUrl(new Blob([doc.hwpLayout.prvImage.bytes], { type: doc.hwpLayout.prvImage.mime }));
    }
  }
  if (doc.office && Array.isArray(doc.office.images)) {
    for (const im of doc.office.images) {
      if (im && im.bytes && !im.url) im.url = makeBlobUrl(new Blob([im.bytes], { type: im.mime || 'application/octet-stream' }));
    }
  }

  state.doc = doc;
  pushRecent(doc);
  renderRecent();
  state.view = 'viewer';
  if (history.pushState) history.pushState({ view: 'viewer' }, '');
  renderViewer();
  window.scrollTo(0, 0);
}

function imageMime(subtype, ext) {
  if (subtype === 'svg' || ext === 'svg') return 'image/svg+xml';
  if (subtype === 'jpeg' || ext === 'jpg' || ext === 'jpeg') return 'image/jpeg';
  if (subtype === 'png') return 'image/png';
  if (subtype === 'webp') return 'image/webp';
  if (subtype === 'gif') return 'image/gif';
  if (subtype === 'bmp') return 'image/bmp';
  return mimeForExt(ext);
}

function scanHtmlActive(text) {
  return {
    scripts: (String(text).match(/<script\b/gi) || []).length,
    events: (String(text).match(/\son[a-z]+\s*=/gi) || []).length,
  };
}

function parseSubtitleState(doc, fmt) {
  const p = parseSubtitles(doc.text, fmt);
  doc.cues = p.cues;
  doc.subWarnings = p.warnings;
  doc.subFailed = p.cues.length === 0 && String(doc.text).trim().length > 0;
}

function currentText(doc) {
  if ((doc.kind === 'srt' || doc.kind === 'vtt') && doc.cues && !doc.subFailed) {
    return doc.kind === 'vtt' ? serializeVtt(doc.cues) : serializeSrt(doc.cues);
  }
  return doc.text == null ? '' : doc.text;
}

/* ---------- 자막 타임스탬프 편집 (안전 검증) ---------- */
function ensureCueDrafts(doc) {
  if (!doc.cues) return;
  const sep = doc.kind === 'vtt' ? '.' : ',';
  for (const c of doc.cues) {
    if (c._si == null) c._si = formatTimestamp(c.start, sep);
    if (c._ei == null) c._ei = formatTimestamp(c.end, sep);
  }
}

function cueDraftState(c) {
  const s = parseTimestamp(c._si);
  const e = parseTimestamp(c._ei);
  if (s == null || e == null) return { ok: false, key: 'srtTimeInvalid' };
  if (e < s) return { ok: false, key: 'srtTimeOrder' };
  return { ok: true, start: s, end: e };
}

function commitCueDrafts(doc) {
  if ((doc.kind !== 'srt' && doc.kind !== 'vtt') || !doc.cues) return { ok: true, errors: [] };
  const errors = [];
  doc.cues.forEach((c, i) => {
    if (c._si == null && c._ei == null) return;
    const st = cueDraftState(c);
    if (!st.ok) { errors.push({ i, key: st.key }); return; }
    c.start = st.start;
    c.end = st.end;
  });
  return { ok: errors.length === 0, errors };
}

function closeDoc() {
  const doc = state.doc;
  if (doc) { disconnectFitObserver(doc, 'docx'); disconnectFitObserver(doc, 'hwp'); }
  if (doc && doc.pdfSess) { try { doc.pdfSess.destroy(); } catch (_) { /* noop */ } doc.pdfSess = null; }
  state.doc = null;
  revokeBlobUrls();
  document.body.classList.remove('immersive');
  document.body.classList.remove('in-viewer');
  exitNativeFullscreen();
  const v = $('viewViewer');
  if (v) { v.replaceChildren(); v.hidden = true; }
  const h = $('viewHome');
  if (h) h.hidden = false;
  state.view = 'home';
}

function requestHome() {
  if (state.view !== 'viewer') return;
  if (history.state && history.state.view === 'viewer') history.back();
  else closeDoc();
}

/* ============================== 오류 화면 ============================== */
function showErrorView(err) {
  closeDoc();
  state.error = err;
  state.view = 'viewer';
  if (history.pushState) history.pushState({ view: 'viewer' }, '');
  renderErrorView(err);
  window.scrollTo(0, 0);
}

function renderErrorView(err) {
  const v = $('viewViewer');
  if (!v) return;
  document.body.classList.remove('immersive', 'in-viewer');
  v.hidden = false;
  $('viewHome').hidden = true;
  const codeText = `${t('errorCodeLabel')} · ${err.code}${err.detail ? ' · ' + err.detail : ''}`;
  const view = el('div', { class: 'card viewer' },
    el('div', { class: 'error-card' },
      el('div', { class: 'error-icon' }, icon('alert', 30)),
      el('h2', { class: 'error-title', text: t('errorTitle') }),
      el('p', { class: 'error-msg', text: t(err.key, err.params) }),
      el('span', { class: 'error-code', text: codeText }),
      el('div', { class: 'error-actions' },
        el('button', { class: 'btn primary', attrs: { type: 'button' }, on: { click: () => $('fileInput').click() } }, icon('upload', 18), el('span', { text: t('openBtn') })),
        el('button', { class: 'btn ghost', attrs: { type: 'button' }, on: { click: requestHome } }, el('span', { text: t('backBtn') }))
      )
    )
  );
  v.replaceChildren(view);
}

/* ============================== 뷰어 렌더 ============================== */
function renderViewer(opts = {}) {
  const doc = state.doc;
  if (!doc) return;
  const v = $('viewViewer');
  v.hidden = false;
  $('viewHome').hidden = true;
  // v3.1: 문서가 열려 있는 동안 화면 전체를 뷰어가 차지(body.in-viewer) · 몰입 모드는 유지
  document.body.classList.add('in-viewer');
  document.body.classList.toggle('immersive', !!doc.ui.immersive);

  if (doc.pdfSess) { try { doc.pdfSess.destroy(); } catch (_) { /* noop */ } doc.pdfSess = null; }
  // v3.3: 다시 그릴 때는 이전 화면 폭 관찰자를 먼저 끊는다(문서 뷰가 새로 만들어지므로)
  disconnectFitObserver(doc, 'docx');
  disconnectFitObserver(doc, 'hwp');

  const filebar = buildFilebar(doc);
  const toolbar = buildToolbar(doc);
  const contentEl = el('div', { class: 'content', attrs: { id: 'content' } });
  const statusEl = el('div', { class: `statusbar${doc.kind === 'pdf' ? ' pdf-status' : ''}`, attrs: { id: 'statusbar' } });
  doc._statusEl = statusEl;
  // v3.1 전체화면 몰입 모드: 작은 반투명 × 닫기 버튼 + 하단 중앙 얇은 페이지/줌 표시
  const imClose = el('button', {
    class: 'immersive-close',
    attrs: { type: 'button', id: 'btnImmersiveClose', 'aria-label': t('immersiveClose'), title: t('immersiveClose') },
    on: { click: () => exitImmersive(doc) },
  }, '×');
  const imHud = el('div', { class: 'immersive-hud', attrs: { id: 'immersiveHud', 'aria-hidden': 'true' } });

  const viewer = el('div', { class: 'card viewer' }, filebar, toolbar, contentEl, statusEl, imClose, imHud);
  viewer.style.setProperty('--rs', String(doc.ui.zoom || 1));
  v.replaceChildren(viewer);
  attachViewerGestures(doc, contentEl);
  doc._noteBtn = null; // v3.4: 다시 그릴 때 이전 안내 알약 버튼 참조를 끊는다
  doc._prvLayout = null; // v3.5: 다시 그릴 때 이전 1쪽 원본 사진 배율 함수 참조를 끊는다
  renderContent(doc, contentEl);
  updateStatus(doc);
  setupDocNote(doc, contentEl, statusEl); // v3.4: 하단 안내문 기본 접힘 + 상태바 [안내 ▾]/[접기 ▴] 알약
  updateZoomLabel(doc);
  updateImmersiveHud(doc);
  if (doc.kind === 'pdf') updatePdfToolbar(doc);
  // Phase 3: 페이지 보기 렌더 후처리 (docx-preview 비동기 렌더 / 한글 A4 페이지 배율 맞춤)
  if (doc.kind === 'docx' && doc.ui.docxTab === 'page' && !doc.ui.docxFallback) {
    startDocxPage(doc);
  } else if (doc.kind === 'hwp' && doc.ui.hwpTab === 'page' && doc._hwpPages) {
    requestAnimationFrame(() => layoutHwpPage(doc));
  }
  if (opts.focusSearch) {
    const inp = v.querySelector('#tbSearch');
    if (inp) { inp.focus(); const L = inp.value.length; try { inp.setSelectionRange(L, L); } catch (_) { /* noop */ } }
  }
}

function buildFilebar(doc) {
  const editable = isTextKind(doc.kind);
  const back = el('button', {
    class: 'icon-btn',
    attrs: { type: 'button', id: 'btnBack', 'aria-label': t('backBtn'), title: t('backBtn') },
    on: { click: requestHome },
  }, icon('arrowLeft', 20));
  const tag = el('span', { class: 'filetype-chip', text: String(doc.ext || doc.kind || 'file').slice(0, 5).toUpperCase() });
  const subParts = [formatBytes(doc.size)];
  if (isTextKind(doc.kind) && doc.encoding) subParts.push(encShort(doc.encoding));
  const meta = el('div', { class: 'filemeta' },
    tag,
    el('div', { class: 'filetitle' },
      el('div', { class: 'fname', text: doc.name, title: doc.name }),
      el('div', { class: 'fsub', text: subParts.join(' · ') })
    )
  );
  const actions = el('div', { class: 'filebar-actions' });
  if (editable) {
    const editing = doc.ui.mode === 'edit';
    actions.append(el('button', {
      class: 'btn ghost small',
      attrs: { type: 'button', id: 'btnMode', 'aria-label': editing ? t('modeReadAria') : t('modeEditAria'), 'aria-pressed': editing ? 'true' : 'false' },
      on: { click: () => toggleMode(doc) },
    }, icon(editing ? 'eye' : 'pen', 17), el('span', { class: 'btn-label', text: editing ? t('modeRead') : t('modeEdit') })));
    actions.append(el('button', {
      class: 'btn primary small',
      attrs: { type: 'button', id: 'btnSave', title: t('saveBtn') },
      on: { click: () => saveCopy(doc) },
    }, icon('download', 17), el('span', { class: 'btn-label', text: t('saveBtn') })));
  }
  return el('div', { class: 'filebar' }, back, meta, actions);
}

function toggleMode(doc) {
  doc.ui.mode = doc.ui.mode === 'read' ? 'edit' : 'read';
  if (doc.kind === 'html' && doc.ui.mode === 'read') doc.ui.htmlTab = 'code';
  renderViewer();
  if (doc.ui.mode === 'edit') {
    const ta = document.querySelector('#viewViewer .textarea, #viewViewer .cue-textarea');
    if (ta) ta.focus({ preventScroll: true });
  }
}

function buildToolbar(doc) {
  const left = el('div', { class: 'tb-left' });
  const mid = el('div', { class: 'tb-mid' });
  const right = el('div', { class: 'tb-right' });
  const sub = el('div', { class: 'tb-sub' });

  // v3.1: 페이지(< 3 / 3 >) · 확대(− 100% +) · 크게보기(⛶) · 내보내기 → 딱 1줄 슬림 배치
  if (doc.kind === 'pdf' && !doc.ai) left.append(buildPdfControls(doc));

  // 통합 확대/축소 — 모든 보기 화면(텍스트·표·자막·코드·ZIP·이미지·PDF)에 공통 적용 (− / 100% / +)
  left.append(buildZoomControls(doc));

  // v3.3: DOCX [페이지 보기 | 간편 읽기] 탭을 툴바 가운데 빈 공간(− 100% + ↔ ⛶ 내보내기)으로 이동
  if (doc.kind === 'docx') mid.append(buildDocxTabs(doc));

  right.append(el('button', {
    class: 'icon-btn fullscreen-btn',
    attrs: { type: 'button', id: 'btnFullscreen', 'aria-label': t('fullscreenAria'), title: t('fullscreenAria') },
    on: { click: () => toggleImmersive(doc) },
  }, icon('fit', 16)));
  right.append(buildExportButton(doc));

  // v3.3: HWP 보기 탭(3개)은 툴바 둘째 줄에 슬림하게 통합 정리(360·390px 겹침 0)
  if (doc.kind === 'hwp') sub.append(buildHwpTabs(doc));

  // 부가 컨트롤(인코딩·탭·검색·정리하기)은 둘째 줄에 — 페이지·확대·내보내기 1줄은 절대 줄바꿈하지 않는다
  if (doc.kind === 'pdf' && doc.ai) sub.append(badge(t('aiCompatibleBadge'), 'info'));
  if (isTextKind(doc.kind)) {
    sub.append(buildEncodingGroup(doc));
    sub.append(el('span', { class: 'enc-status', attrs: { id: 'encStatus' }, text: encodingStatusText(doc) }));
  }
  if (doc.kind === 'html' && doc.ui.mode === 'read') {
    sub.append(buildSeg([
      { id: 'code', label: t('htmlCodeTab') },
      { id: 'preview', label: t('htmlPreviewTab') },
    ], doc.ui.htmlTab, (id) => { doc.ui.htmlTab = id; renderViewer(); }));
  }
  if (doc.kind === 'json' && doc.ui.mode === 'edit') {
    sub.append(el('button', {
      class: 'btn small soft',
      attrs: { type: 'button', id: 'btnFormatJson' },
      on: { click: () => formatJsonInEditor(doc) },
    }, icon('check', 16), el('span', { text: t('jsonFormatBtn') })));
  }
  if ((doc.kind === 'csv' || doc.kind === 'tsv') && doc.ui.mode === 'read') sub.append(buildSearch(doc, 'searchCsvPlaceholder'));
  if ((doc.kind === 'srt' || doc.kind === 'vtt') && doc.ui.mode === 'read' && !doc.subFailed) sub.append(buildSearch(doc, 'searchSrtPlaceholder'));

  const main = el('div', { class: 'tb-main' }, left, mid, right);
  const bar = el('div', { class: 'toolbar', attrs: { id: 'toolbar' } }, main);
  if (sub.childNodes.length) bar.append(sub);
  return bar;
}

/* v3.3: DOCX 보기 방식 탭 — 툴바 가운데로 통합 (id·data-tab 유지) */
function buildDocxTabs(doc) {
  return buildSeg([
    { id: 'page', label: t('docxTabPage') },
    { id: 'simple', label: t('docxTabSimple') },
  ], doc.ui.docxTab, (id) => { doc.ui.docxTab = id; doc._docxPage = null; doc.ui.docxFallback = false; doc.ui.zoom = 1; renderViewer(); }, { id: 'docxTabs', 'aria-label': t('docxTabsAria') }); // v3.5: 보기 전환 시 배율 100%로
}

/* v3.3: HWP 보기 방식 탭 — 툴바 둘째 줄에 슬림하게 (id·data-tab 유지) */
function buildHwpTabs(doc) {
  return buildSeg([
    { id: 'page', label: t('hwpTabPage') },
    { id: 'prvimage', label: t('hwpTabPrv') },
    { id: 'simple', label: t('hwpTabSimple') },
  ], doc.ui.hwpTab, (id) => { doc.ui.hwpTab = id; if (id !== 'page') doc._hwpPages = null; doc.ui.zoom = 1; renderViewer(); }, { id: 'hwpTabs', 'aria-label': t('hwpTabsAria') }); // v3.5: 보기 전환 시 배율 100%로
}

function buildSeg(options, activeId, onSelect, attrs = null) {
  const seg = el('div', { class: 'seg', attrs: { role: 'tablist', ...(attrs || {}) } });
  for (const o of options) {
    const active = o.id === activeId;
    seg.append(el('button', {
      class: `seg-btn${active ? ' active' : ''}`,
      attrs: { type: 'button', role: 'tab', 'aria-selected': active ? 'true' : 'false', 'data-tab': o.id },
      on: { click: () => { if (!active) onSelect(o.id); } },
    }, el('span', { text: o.label })));
  }
  return seg;
}

function buildSearch(doc, placeholderKey) {
  const wrap = el('div', { class: 'search-wrap' });
  wrap.append(icon('search', 16));
  const inp = el('input', {
    class: 'search-input',
    attrs: { type: 'text', id: 'tbSearch', placeholder: t(placeholderKey), 'aria-label': t(placeholderKey), autocomplete: 'off', spellcheck: 'false', enterkeyhint: 'search' },
  });
  inp.value = doc.ui.search;
  inp.addEventListener('input', () => {
    doc.ui.search = inp.value;
    doc.ui.showRows = MAX_TABLE_ROWS_STEP;
    renderViewer({ focusSearch: true });
  });
  wrap.append(inp);
  if (doc.ui.search) {
    wrap.append(el('button', {
      class: 'search-clear',
      attrs: { type: 'button', id: 'btnSearchClear', 'aria-label': t('searchClearAria'), title: t('searchClearAria') },
      on: { click: () => { doc.ui.search = ''; renderViewer({ focusSearch: true }); } },
    }, icon('x', 14)));
  }
  return wrap;
}

function buildExportButton(doc) {
  return el('button', {
    class: 'btn soft',
    attrs: { type: 'button', id: 'btnExport', 'aria-haspopup': 'dialog', title: t('exportBtn') },
    on: { click: () => openExportSheet(doc) },
  }, icon('sliders', 17), el('span', { class: 'export-long', text: t('exportBtn') }), el('span', { class: 'export-short', text: t('exportBtnShort') }));
}

/* ---------- 인코딩 칩 ---------- */
function encodingStatusText(doc) {
  const encName = t('encFull.' + doc.encoding);
  let s = '';
  if (doc.ui.mode === 'edit') {
    s = t('encodingEditNote', { enc: encName });
  } else if (doc.encodingAuto && doc.detected && doc.detected.encoding === doc.encoding) {
    const conf = doc.detected.confidence;
    s = t(conf === 'high' ? 'detectedHigh' : conf === 'medium' ? 'detectedMedium' : 'detectedLow', { enc: encName });
  } else {
    s = `${t('encodingLabel')}: ${encName}`;
  }
  if (doc.decodeErrors > 0) s += ' · ' + t('decodedWithErrors', { n: doc.decodeErrors });
  if (doc.ui.mode === 'read' && looksLikeMojibake(doc.text)) s += ' · ' + t('mojibakeWarn');
  return s;
}

function buildEncodingGroup(doc) {
  const wrap = el('div', { class: 'enc-group', attrs: { role: 'group', 'aria-label': t('encodingLabel') } });
  for (const e of ENCODINGS) {
    const active = doc.encoding === e.id;
    wrap.append(el('button', {
      class: `enc-chip${active ? ' active' : ''}`,
      attrs: { type: 'button', 'aria-pressed': active ? 'true' : 'false', title: t('encFull.' + e.id), 'data-enc': e.id },
      on: { click: () => switchEncoding(doc, e.id) },
    }, t('enc.' + e.id)));
  }
  return wrap;
}

function switchEncoding(doc, encId) {
  if (doc.encoding === encId && !doc.encodingAuto) return;
  const dec = decodeBytes(doc.bytes, encId);
  doc.encoding = encId;
  doc.encodingAuto = false;
  doc.decodeErrors = dec.replacements;
  doc.text = dec.text;
  doc.originalText = dec.text;
  doc.edited = false;
  if (doc.kind === 'srt' || doc.kind === 'vtt') parseSubtitleState(doc, doc.kind);
  if (doc.kind === 'html') doc.htmlInfo = scanHtmlActive(doc.text);
  renderViewer();
  toast(t('encodingChanged', { enc: t('encFull.' + encId) }));
}

/* ---------- 통합 확대/축소 (− / 100% / +) — 50% ~ 250% · 큰 터치 버튼 ---------- */
const ZOOM_MIN = 0.5;
const ZOOM_MAX = 2.5;
const ZOOM_STEP = 0.25;

function clampZoom(z) {
  const n = Number(z);
  if (!Number.isFinite(n)) return 1;
  return Math.max(ZOOM_MIN, Math.min(ZOOM_MAX, Math.round(n * 100) / 100));
}

function imgTransform(ui) {
  return `translate(${Math.round(ui.imgPan.x)}px, ${Math.round(ui.imgPan.y)}px) scale(${ui.zoom})`;
}

/** v3.1 두 손가락 핀치 줌 범위: 50%~300% (툴바 − / + 버튼은 기존 50%~250% 유지) */
const PINCH_MIN = 0.5;
const PINCH_MAX = 3.0;
function clampPinch(z) {
  const n = Number(z);
  if (!Number.isFinite(n)) return 1;
  return Math.max(PINCH_MIN, Math.min(PINCH_MAX, Math.round(n * 100) / 100));
}

function updateZoomLabel(doc) {
  const pct = document.getElementById('zoomPct');
  if (pct) pct.textContent = `${Math.round((doc.ui.zoom || 1) * 100)}%`;
  updateImmersiveHud(doc);
}

/** 확대/축소 적용: 텍스트류는 CSS 변수(--rs) 글자 배율, 이미지는 스크롤 캔버스+transform, PDF는 pdf.js 재렌더 */
function applyZoom(doc) {
  const viewer = document.querySelector('#viewViewer .viewer');
  if (viewer) viewer.style.setProperty('--rs', String(doc.ui.zoom || 1));
  if (doc.kind === 'image' && typeof doc._imgLayout === 'function') {
    doc._imgLayout();
  } else if (doc.kind === 'hwp' && doc.ui.hwpTab === 'prvimage' && typeof doc._prvLayout === 'function') {
    doc._prvLayout(); // v3.5: HWP 1쪽 원본 사진도 확대·축소
  } else {
    const img = document.querySelector('#viewViewer .img-el');
    if (img) img.style.transform = imgTransform(doc.ui);
  }
  if (doc.kind === 'docx' && doc._docxPage && doc.ui.docxTab === 'page') layoutDocxPage(doc);
  if (doc.kind === 'hwp' && doc._hwpPages && doc.ui.hwpTab === 'page') layoutHwpPage(doc);
  updateZoomLabel(doc);
  if (doc.kind === 'pdf' && doc.pdfSess) {
    doc.pdfSess.setZoom(doc.ui.zoom || 1).catch(() => { /* 렌더 오류는 세션 내부에서 처리 */ });
  }
}

/* ============================== v3.5: 전 형식 공통 '핀치 중심점(초점) 줌' 엔진 ==============================
   원리: 두 손가락 중점(또는 − / + 버튼은 뷰포트 한가운데) 아래의 '문서 좌표'를 먼저 기억해 두고,
         배율을 바꾼 직후 그 문서 좌표가 같은 화면 위치에 다시 오도록 scrollLeft / scrollTop을 보정한다.
   - 페이지형(DOCX·HWP A4 페이지 / 이미지 / HWP 1쪽 원본 사진 / PDF): 확대 표면의 실제 사각형(rect) 기준
     비율 좌표(u, v)를 기억 → 확대·축소 뒤에도 같은 지점이 손가락 밑에 그대로 머문다.
   - 글자 재배치형(DOCX·HWP 간편 읽기 / PPTX / HWPX / XLSX / 텍스트): 글자 배율(--rs)이 바뀌며 줄바꿈이
     다시 흐르므로 현재 배율 기준 문서 좌표(nx, ny)를 기억해 보정한다(브라우저 글자 확대와 같은 방식).
   - 내용이 가로로 화면보다 좁아지면(축소) 왼쪽에 치우치지 않게 가운데 정렬을 유지한다(scrollLeft = 0, CSS 가운데 정렬).
   - transform-origin: 0 0 + 단순 scale() 확대(왼쪽 위 모서리 고정)는 쓰지 않는다. */
function zoomViewport(scroller) {
  const r = scroller.getBoundingClientRect();
  return {
    left: r.left + scroller.clientLeft, top: r.top + scroller.clientTop,
    width: scroller.clientWidth, height: scroller.clientHeight,
  };
}

/** 지금 보기의 스크롤 상자와 확대 표면을 돌려준다 (v3.5 전 형식) */
function zoomTarget(doc) {
  const root = document.getElementById('content');
  if (!root || !doc) return null;
  const q = (s) => root.querySelector(s);
  if (doc.kind === 'pdf') {
    const sc = q('.pdf-scroll');
    if (!sc) return null;
    return { scroller: sc, surface: q('.pdf-canvas'), mode: 'scaled' };
  }
  if (doc.kind === 'image') {
    const sc = q('.img-stage'); const img = q('.img-el');
    return (sc && img) ? { scroller: sc, surface: img, mode: 'scaled' } : null;
  }
  if (doc.kind === 'docx') {
    if (doc.ui.docxTab === 'page' && !doc.ui.docxFallback) {
      const sc = q('.docx-page-view'); const surf = q('.docx-wrapper');
      return (sc && surf) ? { scroller: sc, surface: surf, mode: 'scaled' } : null;
    }
    const sc = q('.office-preview');
    return sc ? { scroller: sc, surface: null, mode: 'reflow' } : null;
  }
  if (doc.kind === 'hwp') {
    if (doc.ui.hwpTab === 'page' && doc._hwpPages) {
      const sc = q('.hwp-page-view'); const surf = q('#hwpPages');
      return (sc && surf) ? { scroller: sc, surface: surf, mode: 'scaled' } : null;
    }
    if (doc.ui.hwpTab === 'prvimage') {
      const sc = q('.hwp-prv-wrap'); const img = q('.hwp-prv-img');
      return (sc && img) ? { scroller: sc, surface: img, mode: 'scaled' } : null;
    }
    const sc = q('.office-preview');
    return sc ? { scroller: sc, surface: null, mode: 'reflow' } : null;
  }
  if (doc.kind === 'pptx') {
    const sc = q('.pptx-view');
    return sc ? { scroller: sc, surface: null, mode: 'reflow' } : null;
  }
  if (doc.kind === 'hwpx') {
    const sc = q('.office-preview');
    return sc ? { scroller: sc, surface: null, mode: 'reflow' } : null;
  }
  if (doc.kind === 'xlsx') {
    const sc = q('.table-scroll');
    return sc ? { scroller: sc, surface: null, mode: 'reflow' } : null;
  }
  if (isTextKind(doc.kind)) {
    if (doc.kind === 'html' && doc.ui.mode === 'read' && doc.ui.htmlTab === 'preview') return null; // 샌드박스 iframe은 확대 대상 아님
    const sc = q('.text-view, .code-view, .md-preview, .table-scroll, .cue-list, .textarea');
    return sc ? { scroller: sc, surface: null, mode: 'reflow' } : null;
  }
  return null;
}

/** 화면 좌표 (fx, fy) 아래의 문서 위치를 기억한다 */
function captureZoomAnchor(doc, fx, fy) {
  const tgt = zoomTarget(doc);
  if (!tgt || !tgt.scroller || !tgt.scroller.isConnected) return null;
  const sc = tgt.scroller;
  const vp = zoomViewport(sc);
  if (tgt.mode === 'scaled') {
    const s = tgt.surface;
    if (!s || !s.isConnected) return null;
    const r = s.getBoundingClientRect();
    if (r.width < 1 || r.height < 1) return null;
    return { mode: 'scaled', fx, fy, u: (fx - r.left) / r.width, v: (fy - r.top) / r.height };
  }
  const z = doc.ui.zoom || 1;
  return { mode: 'reflow', fx, fy, nx: (fx - vp.left + sc.scrollLeft) / z, ny: (fy - vp.top + sc.scrollTop) / z };
}

/** 배율이 바뀐 뒤, 기억한 문서 위치가 다시 (fx, fy)에 오도록 스크롤을 보정한다 */
function restoreZoomAnchor(doc, anchor) {
  if (!anchor) return;
  const tgt = zoomTarget(doc);
  if (!tgt || !tgt.scroller || !tgt.scroller.isConnected) return;
  const sc = tgt.scroller;
  const vp = zoomViewport(sc);
  if (anchor.mode === 'scaled') {
    const s = tgt.surface;
    if (!s || !s.isConnected) return;
    const r = s.getBoundingClientRect();
    if (r.width < 1 || r.height < 1) return;
    const wantLeft = anchor.fx - anchor.u * r.width;
    const wantTop = anchor.fy - anchor.v * r.height;
    // 가로: 내용이 화면보다 좁으면 왼쪽으로 치우치지 않게 가운데 정렬(CSS) 유지 → scrollLeft = 0
    //       넓으면 손가락 밑 지점이 그대로 머물도록 보정(브라우저가 0~최대 범위로 자동 클램핑)
    if (r.width <= vp.width + 1) sc.scrollLeft = 0;
    else sc.scrollLeft += (r.left - wantLeft);
    // 세로: 내용이 화면보다 짧으면 브라우저가 0으로 클램프 → 위쪽 정렬로 돌아간다
    sc.scrollTop += (r.top - wantTop);
  } else {
    const z = doc.ui.zoom || 1;
    sc.scrollLeft = Math.max(0, anchor.nx * z - (anchor.fx - vp.left));
    sc.scrollTop = Math.max(0, anchor.ny * z - (anchor.fy - vp.top));
  }
}

/** 배율 z를 적용한다. PDF는 재렌더(비동기)가 끝난 뒤 앵커를 보정한다 */
function commitZoom(doc, z, anchor) {
  doc.ui.zoom = z;
  if (doc.kind === 'pdf' && doc.pdfSess) {
    const sess = doc.pdfSess;
    updateZoomLabel(doc);
    return Promise.resolve(sess.setZoom(z)).then(() => {
      if (state.doc === doc && doc.pdfSess === sess) restoreZoomAnchor(doc, anchor);
    }).catch(() => { /* 렌더 오류는 세션 내부에서 처리 */ });
  }
  applyZoom(doc);
  restoreZoomAnchor(doc, anchor);
  return null;
}

/** − / + 버튼: 뷰포트 한가운데의 문서 좌표를 그대로 유지하며 확대·축소 */
function setZoom(doc, next) {
  const z = clampZoom(next);
  const tgt = zoomTarget(doc);
  if (tgt && tgt.scroller && tgt.scroller.isConnected) {
    const vp = zoomViewport(tgt.scroller);
    const anchor = captureZoomAnchor(doc, vp.left + vp.width / 2, vp.top + vp.height / 2);
    commitZoom(doc, z, anchor);
    return;
  }
  doc.ui.zoom = z;
  applyZoom(doc);
}

/** 100% 초기화 — 전체 보기 · 맨 위/왼쪽으로 */
function resetZoom(doc) {
  const back = () => {
    const t = zoomTarget(doc);
    if (t && t.scroller && t.scroller.isConnected) {
      try { t.scroller.scrollLeft = 0; t.scroller.scrollTop = 0; } catch (_) { /* noop */ }
    }
  };
  if (doc.kind === 'pdf' && doc.pdfSess) {
    const sess = doc.pdfSess;
    doc.ui.zoom = 1;
    updateZoomLabel(doc);
    Promise.resolve(sess.setZoom(1)).then(() => { if (state.doc === doc && doc.pdfSess === sess) back(); }).catch(() => { /* noop */ });
    return;
  }
  doc.ui.zoom = 1;
  applyZoom(doc);
  back();
}

function buildZoomControls(doc) {
  const pct = `${Math.round((doc.ui.zoom || 1) * 100)}%`;
  return el('div', { class: 'zoom-group', attrs: { role: 'group', 'aria-label': t('zoomGroupAria') } },
    el('button', {
      class: 'zoom-btn',
      attrs: { type: 'button', id: 'btnZoomOut', 'aria-label': t('zoomOut'), title: t('zoomOut') },
      on: { click: () => setZoom(doc, (doc.ui.zoom || 1) - ZOOM_STEP) },
    }, '−'),
    el('button', {
      class: 'zoom-pct',
      attrs: { type: 'button', id: 'zoomPct', 'aria-label': t('zoomResetAria'), title: t('zoomResetAria') },
      on: { click: () => { doc.ui.imgPan = { x: 0, y: 0 }; resetZoom(doc); } }, // v3.5: 100% 초기화(맨 위·왼쪽)
    }, pct),
    el('button', {
      class: 'zoom-btn',
      attrs: { type: 'button', id: 'btnZoomIn', 'aria-label': t('zoomIn'), title: t('zoomIn') },
      on: { click: () => setZoom(doc, (doc.ui.zoom || 1) + ZOOM_STEP) },
    }, '+'),
  );
}

/* ---------- PDF 컨트롤 (쪽 이동만 — 확대/축소는 통합 zoom-group 사용) ---------- */
function buildPdfControls(doc) {
  const wrap = el('div', { class: 'pdf-toolbar-inline' });
  const prev = el('button', {
    class: 'icon-btn',
    attrs: { type: 'button', id: 'pdfPrevBtn', 'aria-label': t('pdfPrev'), title: t('pdfPrev') },
    on: { click: () => { if (doc.pdfSess) doc.pdfSess.goTo((doc.pdfPage || 1) - 1); } },
  }, icon('chevronLeft', 18));
  const inp = el('input', {
    class: 'pdf-page-input',
    attrs: { type: 'number', min: '1', max: String(doc.pdfTotal || 1), value: String(doc.pdfPage || 1), id: 'pdfPageInput', 'aria-label': t('pdfPageInputAria'), inputmode: 'numeric' },
  });
  inp.addEventListener('change', () => { if (doc.pdfSess) doc.pdfSess.goTo(inp.value); });
  const total = el('span', { class: 'pdf-page-total', attrs: { id: 'pdfPageTotal' }, text: `/ ${doc.pdfTotal || 0}` });
  const next = el('button', {
    class: 'icon-btn',
    attrs: { type: 'button', id: 'pdfNextBtn', 'aria-label': t('pdfNext'), title: t('pdfNext') },
    on: { click: () => { if (doc.pdfSess) doc.pdfSess.goTo((doc.pdfPage || 1) + 1); } },
  }, icon('chevronRight', 18));
  wrap.append(prev, inp, total, next);
  return wrap;
}

function updatePdfToolbar(doc) {
  const root = $('viewViewer');
  if (!root) return;
  const inp = root.querySelector('#pdfPageInput');
  const total = root.querySelector('#pdfPageTotal');
  if (total) total.textContent = `/ ${doc.pdfTotal || 0}`;
  if (inp) {
    inp.max = String(doc.pdfTotal || 1);
    if (document.activeElement !== inp) inp.value = String(doc.pdfPage || 1);
  }
  const prev = root.querySelector('#pdfPrevBtn');
  if (prev) prev.disabled = (doc.pdfPage || 1) <= 1;
  const next = root.querySelector('#pdfNextBtn');
  if (next) next.disabled = (doc.pdfPage || 1) >= (doc.pdfTotal || 1);
  updateImmersiveHud(doc);
}

/* ============================== v3.1: 전체화면 몰입 모드 · 핀치 줌 ============================== */
const DOUBLE_TAP_MS = 300;
const DOUBLE_TAP_SLOP = 26;

function isImmersive() {
  return !!(state.doc && state.doc.ui && state.doc.ui.immersive);
}

function isInteractiveTarget(target) {
  const node = target && target.nodeType === 1 ? target : (target && target.parentElement);
  if (!node || !node.closest) return false;
  return !!node.closest('button, a, input, textarea, select, label, summary, iframe');
}

/** 몰입 모드 하단 중앙의 아주 얇은 페이지/줌 표시 */
function updateImmersiveHud(doc) {
  const hud = document.getElementById('immersiveHud');
  if (!hud || !doc || !doc.ui) return;
  const pct = `${Math.round((doc.ui.zoom || 1) * 100)}%`;
  let txt = pct;
  if (doc.kind === 'pdf' && doc.pdfTotal) txt = `${doc.pdfPage || 1} / ${doc.pdfTotal} · ${pct}`;
  hud.textContent = txt;
}

/** 브라우저/WebView 전체화면 시도(실패해도 CSS 고정 몰입 모드가 100% 동작) */
function requestNativeFullscreen() {
  try {
    const el = document.documentElement;
    if (!document.fullscreenElement && el && typeof el.requestFullscreen === 'function') {
      const p = el.requestFullscreen({ navigationUI: 'hide' });
      if (p && typeof p.catch === 'function') p.catch(() => { /* WebView 등 막힘 → CSS 고정 모드 사용 */ });
    }
  } catch (_) { /* noop */ }
}
function exitNativeFullscreen() {
  try {
    if (document.fullscreenElement && typeof document.exitFullscreen === 'function') {
      const p = document.exitFullscreen();
      if (p && typeof p.catch === 'function') p.catch(() => { /* noop */ });
    }
  } catch (_) { /* noop */ }
}

let skipNextPop = false;

function relayoutImmersive(doc) {
  if (!doc || state.doc !== doc) return;
  if (doc.kind === 'docx' && doc._docxPage) layoutDocxPage(doc);
  if (doc.kind === 'hwp' && doc._hwpPages) layoutHwpPage(doc);
  if (doc.kind === 'image' && typeof doc._imgLayout === 'function') doc._imgLayout();
  if (doc.kind === 'hwp' && doc.ui.hwpTab === 'prvimage' && typeof doc._prvLayout === 'function') doc._prvLayout();
  if (doc.kind === 'pdf' && doc.pdfSess) doc.pdfSess.setZoom(doc.ui.zoom || 1).catch(() => { /* noop */ });
  updateImmersiveHud(doc);
}

function enterImmersive(doc) {
  if (!doc || !doc.ui || doc.ui.immersive) return;
  doc.ui.immersive = true;
  document.body.classList.add('immersive');
  requestNativeFullscreen();
  if (history.pushState) history.pushState({ view: 'viewer', immersive: true }, '');
  updateImmersiveHud(doc);
  requestAnimationFrame(() => relayoutImmersive(doc));
}

function exitImmersive(doc, opts = {}) {
  if (!doc || !doc.ui || !doc.ui.immersive) return;
  doc.ui.immersive = false;
  document.body.classList.remove('immersive');
  exitNativeFullscreen();
  updateImmersiveHud(doc);
  if (!opts.fromPop && history.state && history.state.immersive) {
    skipNextPop = true;
    history.back();
  }
  requestAnimationFrame(() => relayoutImmersive(doc));
}

function toggleImmersive(doc) {
  if (!doc || !doc.ui) return;
  if (doc.ui.immersive) exitImmersive(doc);
  else enterImmersive(doc);
}

/** 문서 영역 제스처: 더블탭(300ms 이내 2연속 탭)·더블클릭 → 전체화면 몰입 모드 · 두 손가락 핀치 줌(50~300%) */
function attachViewerGestures(doc, box) {
  // 1) 더블클릭(마우스·데스크톱) → 몰입 모드 진입/복귀
  box.addEventListener('dblclick', (e) => {
    if (state.doc !== doc) return;
    if (isInteractiveTarget(e.target)) return;
    if (box._lastTouchToggle && (Date.now() - box._lastTouchToggle) < 700) return; // 터치 더블탭이 이미 처리함
    e.preventDefault();
    toggleImmersive(doc);
  });

  // 2) 더블탭(터치) → 몰입 모드 진입/복귀
  let lastTapAt = 0;
  let lastTapX = 0;
  let lastTapY = 0;
  let swipe = null; // v3.2: 한 손가락 좌우 스와이프 상태 (PDF 페이지 넘김)
  box.addEventListener('touchend', (e) => {
    if (state.doc !== doc) return;
    if (e.touches && e.touches.length > 0) return;
    if (!e.changedTouches || e.changedTouches.length !== 1) return;
    if (doc._pinchActive) { lastTapAt = 0; return; }
    if (swipe && swipe.moved) { lastTapAt = 0; return; } // 스와이프한 손가락은 더블탭으로 치지 않는다
    if (isInteractiveTarget(e.target)) { lastTapAt = 0; return; }
    const tp = e.changedTouches[0];
    const now = Date.now();
    if (lastTapAt && (now - lastTapAt) <= DOUBLE_TAP_MS &&
        Math.abs(tp.clientX - lastTapX) <= DOUBLE_TAP_SLOP && Math.abs(tp.clientY - lastTapY) <= DOUBLE_TAP_SLOP) {
      lastTapAt = 0;
      box._lastTouchToggle = now;
      toggleImmersive(doc);
    } else {
      lastTapAt = now; lastTapX = tp.clientX; lastTapY = tp.clientY;
    }
  }, { passive: true });

  // 3) 두 손가락 핀치 줌 (50% ~ 300%) — v3.5: 두 손가락 중점(midpoint) 아래 문서 좌표를 붙잡고 확대·축소
  //    · 한 손가락 스크롤/팬은 건드리지 않는다 · PDF는 손가락 중 CSS 미리보기 → 손을 떼면 최종 배율로 선명하게 재렌더
  let pinch = null;
  const touchDist = (a, b) => Math.hypot(a.clientX - b.clientX, a.clientY - b.clientY);
  const touchMid = (a, b) => ({ x: (a.clientX + b.clientX) / 2, y: (a.clientY + b.clientY) / 2 });
  box.addEventListener('touchstart', (e) => {
    if (state.doc !== doc) return;
    if (e.touches && e.touches.length === 2) {
      const d0 = touchDist(e.touches[0], e.touches[1]);
      if (d0 < 8) return;
      const mid = touchMid(e.touches[0], e.touches[1]);
      pinch = { startDist: d0, startZoom: doc.ui.zoom || 1, pending: null, raf: 0, mx: mid.x, my: mid.y, pdf: null };
      if (doc.kind === 'pdf') startPdfPinch(doc, pinch, mid.x, mid.y);
      doc._pinchActive = true;
      lastTapAt = 0;
      if (e.cancelable) e.preventDefault();
    }
  }, { passive: false });
  box.addEventListener('touchmove', (e) => {
    if (!pinch) return;
    if (!e.touches || e.touches.length !== 2) return;
    if (e.cancelable) e.preventDefault();
    const d = touchDist(e.touches[0], e.touches[1]);
    if (d < 8) return;
    const mid = touchMid(e.touches[0], e.touches[1]);
    pinch.mx = mid.x; pinch.my = mid.y; // v3.5: 손가락 중점이 움직여도 그 아래 문서 좌표를 계속 붙잡는다
    pinch.pending = clampPinch(pinch.startZoom * (d / pinch.startDist));
    if (!pinch.raf) {
      pinch.raf = requestAnimationFrame(() => {
        if (!pinch) return;
        pinch.raf = 0;
        applyPinchPreview(doc, pinch, pinch.pending != null ? pinch.pending : pinch.startZoom);
      });
    }
  }, { passive: false });
  const endPinch = (e) => {
    if (!pinch) return;
    if (e && e.touches && e.touches.length >= 2) return;
    const active = pinch;
    pinch = null;
    if (active.raf) cancelAnimationFrame(active.raf);
    doc._pinchActive = false;
    const z = clampPinch(active.pending != null ? active.pending : active.startZoom);
    if (doc.kind === 'pdf' && doc._pdfEls && doc._pdfEls.stage) {
      doc._pdfEls.stage.style.transform = '';
      doc._pdfEls.stage.style.transformOrigin = '';
    }
    if (doc.kind === 'pdf') {
      // v3.5: 핀치를 시작할 때 잡았던 페이지 지점(u, v)이 마지막 손가락 중점 자리로 오도록 재렌더 뒤 보정
      const anchor = active.pdf ? { mode: 'scaled', fx: active.mx, fy: active.my, u: active.pdf.u, v: active.pdf.v } : null;
      commitZoom(doc, z, anchor); // 최종 배율로 확정 (PDF는 이때 그 배율로 다시 렌더)
    } else {
      // v3.5: 마지막 손가락 중점 아래의 문서 좌표를 기억 → 최종 배율 확정 후 그 자리로 보정
      const anchor = captureZoomAnchor(doc, active.mx, active.my);
      commitZoom(doc, z, anchor);
    }
    updateImmersiveHud(doc);
  };
  box.addEventListener('touchend', endPinch, { passive: true });
  box.addEventListener('touchcancel', endPinch, { passive: true });

  // 4) v3.2: PDF 한 손가락 좌/우 스와이프(밀기) 페이지 넘김
  //    · 100% 기본 배율(scale ≤ 1.02)이고 가로 스크롤이 없을 때만
  //    · 왼쪽으로 밀기(dx < 0) → 다음 페이지 · 오른쪽으로 밀기(dx > 0) → 이전 페이지
  //    · |dx| ≥ 55px && |dx| > |dy| × 1.5 · 두 손가락 핀치·세로 스크롤·더블탭과 충돌하지 않는다
  const swipeEligible = () => {
    if (state.doc !== doc || doc.kind !== 'pdf' || !doc.pdfSess) return false;
    if ((doc.ui.zoom || 1) > 1.02) return false;
    const s = doc._pdfEls && doc._pdfEls.scroll;
    if (!s) return false;
    return s.scrollWidth <= s.clientWidth + 2; // 가로로 넘칠 때는 가로 팬이 우선
  };
  box.addEventListener('touchstart', (e) => {
    if (state.doc !== doc) return;
    if (!e.touches || e.touches.length !== 1) { swipe = null; return; }
    if (doc._pinchActive || pinch) { swipe = null; return; }
    if (!swipeEligible()) { swipe = null; return; }
    const tp = e.touches[0];
    swipe = { id: tp.identifier, x0: tp.clientX, y0: tp.clientY, moved: false, horizontal: false, cancelled: false };
  }, { passive: true });
  box.addEventListener('touchmove', (e) => {
    if (!swipe) return;
    if (state.doc !== doc || doc._pinchActive || pinch) { swipe.cancelled = true; return; }
    if (!e.touches || e.touches.length !== 1) { swipe.cancelled = true; return; }
    const tp = e.touches[0];
    const dx = tp.clientX - swipe.x0;
    const dy = tp.clientY - swipe.y0;
    const adx = Math.abs(dx), ady = Math.abs(dy);
    if (!swipe.horizontal) {
      if (adx >= 12 && adx > ady * 1.2) swipe.horizontal = true;
      else if (ady >= 12 && ady >= adx) { swipe.cancelled = true; return; } // 세로 스크롤에 양보
      else return;
    }
    swipe.moved = true;
    const stage = doc._pdfEls && doc._pdfEls.stage;
    if (stage) {
      const k = Math.max(-1, Math.min(1, dx / 180));
      stage.style.transition = 'none';
      stage.style.transform = `translateX(${(k * 20).toFixed(1)}px)`;
    }
  }, { passive: true });
  const endSwipe = (e) => {
    if (!swipe) return;
    const s = swipe;
    swipe = null;
    const stage = doc._pdfEls && doc._pdfEls.stage;
    if (stage) { stage.style.transition = ''; stage.style.transform = ''; }
    if (e && e.type === 'touchcancel') return;
    if (!s.moved || s.cancelled || doc._pinchActive) return;
    if (!doc.pdfSess || state.doc !== doc) return;
    if (!e || !e.changedTouches || !e.changedTouches.length) return;
    const tp = e.changedTouches[0];
    const dx = tp.clientX - s.x0;
    const dy = tp.clientY - s.y0;
    if (Math.abs(dx) < SWIPE_MIN_DX) return;
    if (Math.abs(dx) <= Math.abs(dy) * SWIPE_DIR_RATIO) return;
    lastTapAt = 0;
    const cur = doc.pdfPage || 1;
    const next = dx < 0 ? cur + 1 : cur - 1;
    if (next < 1 || next > (doc.pdfTotal || 1)) return;
    flipPdfToPage(doc, next, dx < 0 ? 'next' : 'prev');
  };
  box.addEventListener('touchend', endSwipe, { passive: true });
  box.addEventListener('touchcancel', endSwipe, { passive: true });
}

/* ============================== v3.2: PDF 좌우 스와이프 페이지 넘김 ============================== */
const SWIPE_MIN_DX = 55;      // 이만큼 이상 밀어야 페이지가 넘어간다
const SWIPE_DIR_RATIO = 1.5;  // |dx| > |dy| × 1.5 → 가로로 민 것만 인정 (세로 스크롤과 충돌 0)

/** 페이지를 바꾸고 살짝 미끄러지는 피드백 애니메이션을 준다 (상단 < 1 / 13 > · 하단 HUD는 onPageChange가 자동 동기화) */
function flipPdfToPage(doc, page, dir) {
  if (!doc || !doc.pdfSess) return;
  const stage = doc._pdfEls && doc._pdfEls.stage;
  if (stage) {
    stage.classList.remove('pdf-flip-next', 'pdf-flip-prev');
    void stage.offsetWidth; // 애니메이션을 처음부터 다시 시작
    stage.classList.add(dir === 'next' ? 'pdf-flip-next' : 'pdf-flip-prev');
    setTimeout(() => { try { stage.classList.remove('pdf-flip-next', 'pdf-flip-prev'); } catch (_) { /* noop */ } }, 260);
  }
  doc.pdfSess.goTo(page).catch(() => { /* 렌더 오류는 세션 내부에서 처리 */ });
}

/* ---------- v3.5: PDF 핀치 미리보기 — 두 손가락 중점 아래 페이지 지점을 붙잡고 CSS로 즉시 확대 ----------
   (손을 떼면 endPinch가 최종 배율로 선명하게 재렌더하고, 기억한 페이지 지점을 같은 자리로 보정한다) */
function startPdfPinch(doc, pinch, mx, my) {
  const els = doc._pdfEls;
  if (!els || !els.stage) return;
  els.stage.style.transform = '';
  els.stage.style.transformOrigin = '';
  const cv = els.stage.querySelector('.pdf-canvas');
  if (!cv) return;
  const cr = cv.getBoundingClientRect();
  const sr = els.stage.getBoundingClientRect();
  if (cr.width < 1 || cr.height < 1) return;
  pinch.pdf = {
    u: (mx - cr.left) / cr.width, v: (my - cr.top) / cr.height,
    ox: cr.left - sr.left, oy: cr.top - sr.top, sx: sr.left, sy: sr.top,
    w: cr.width, h: cr.height,
  };
}

function applyPdfPinchPreview(doc, pinch, z) {
  const p = pinch.pdf;
  if (!p) return;
  const els = doc._pdfEls;
  if (!els || !els.stage || !els.scroll) return;
  const stage = els.stage, sc = els.scroll;
  const k = Math.max(0.2, Math.min(4, z / (pinch.startZoom || 1)));
  const vp = zoomViewport(sc);
  const scaledW = p.w * k, scaledH = p.h * k;
  // 가로: 화면보다 좁아지면 가운데 정렬(최종 렌더와 같은 규칙) · 넓으면 손가락 밑 지점 고정 + 경계 클램프
  let left;
  if (scaledW <= vp.width + 0.5) {
    left = vp.left + (vp.width - scaledW) / 2;
  } else {
    left = pinch.mx - p.u * scaledW;
    left = Math.min(vp.left, Math.max(vp.left + vp.width - scaledW, left));
  }
  // 세로: 화면보다 짧아지면 맨 위(최종 스크롤과 같은 규칙) · 길면 손가락 밑 지점 고정 + 경계 클램프
  let top;
  if (scaledH <= vp.height + 0.5) {
    top = vp.top;
  } else {
    top = pinch.my - p.v * scaledH;
    top = Math.min(vp.top, Math.max(vp.top + vp.height - scaledH, top));
  }
  const tx = left - p.sx - k * p.ox;
  const ty = top - p.sy - k * p.oy;
  stage.style.transformOrigin = '0 0';
  stage.style.transform = `translate(${tx.toFixed(2)}px, ${ty.toFixed(2)}px) scale(${Math.round(k * 10000) / 10000})`;
}

function applyPinchPreview(doc, pinch, z) {
  const next = clampPinch(z);
  if (doc.kind === 'pdf') {
    doc.ui.zoom = next;
    updateZoomLabel(doc); // 툴바 − 100% + 숫자와 실시간 동기화
    updateImmersiveHud(doc);
    applyPdfPinchPreview(doc, pinch, next);
    return;
  }
  // v3.5: 전 형식 공통 — 두 손가락 중점 아래의 문서 좌표를 먼저 기억하고, 배율을 바꾼 뒤 그 자리로 보정
  const anchor = captureZoomAnchor(doc, pinch.mx, pinch.my);
  doc.ui.zoom = next;
  applyZoom(doc);
  restoreZoomAnchor(doc, anchor);
  updateImmersiveHud(doc);
}

/* ============================== 콘텐츠 렌더 ============================== */
function renderContent(doc, box) {
  box.replaceChildren();
  switch (doc.kind) {
    case 'txt': case 'log': case 'ini': case 'cfg': renderPlain(doc, box); break;
    case 'md': renderMarkdownView(doc, box); break;
    case 'csv': case 'tsv': renderCsvView(doc, box); break;
    case 'srt': case 'vtt': renderSubtitleView(doc, box); break;
    case 'json': renderJsonView(doc, box); break;
    case 'xml': renderXmlView(doc, box); break;
    case 'yaml': renderYamlView(doc, box); break;
    case 'html': renderHtmlView(doc, box); break;
    case 'image': renderImageView(doc, box); break;
    case 'pdf': renderPdfView(doc, box); break;
    case 'zip': renderZipView(doc, box); break;
    case 'docx': renderDocxView(doc, box); break;
    case 'xlsx': renderXlsxView(doc, box); break;
    case 'pptx': renderPptxView(doc, box); break;
    case 'hwpx': renderHwpxView(doc, box); break;
    case 'hwp': renderHwpView(doc, box); break;
    default: box.append(el('p', { class: 'note-line', text: t('err.DVE-107') }));
  }
}

function addTextBanners(doc, box) {
  const wb = docWarnBanner(doc);
  if (wb) box.append(wb);
}

function makeLiveTextarea(doc, opts = {}) {
  const ta = el('textarea', {
    class: opts.class || 'textarea',
    attrs: { spellcheck: 'false', 'aria-label': opts.ariaLabel || doc.name, ...(opts.rows ? { rows: opts.rows } : {}) },
  });
  ta.value = opts.value != null ? opts.value : doc.text;
  ta.addEventListener('input', () => {
    if (opts.onInput) opts.onInput(ta.value);
    else { doc.text = ta.value; doc.edited = doc.text !== doc.originalText; }
    updateStatus(doc);
  });
  return ta;
}

function renderPlain(doc, box) {
  addTextBanners(doc, box);
  if (doc.ui.mode === 'edit') {
    box.append(makeLiveTextarea(doc));
    return;
  }
  const pre = el('pre', { class: 'text-view', attrs: { tabindex: '0' } });
  pre.textContent = doc.text;
  box.append(pre);
}

function renderMarkdownView(doc, box) {
  addTextBanners(doc, box);
  if (doc.ui.mode === 'edit') {
    box.append(makeLiveTextarea(doc), el('p', { class: 'note-line foot-note', text: t('mdEditHint') }));
    return;
  }
  if (!doc.text.trim()) { box.append(el('p', { class: 'note-line', text: t('mdPreviewEmpty') })); return; }
  const md = el('div', { class: 'md-preview' });
  md.innerHTML = renderMarkdown(doc.text); // DOMPurify 정화 결과만 삽입
  attachLinkHandler(md);
  box.append(md, el('p', { class: 'note-line foot-note', text: t('mdSanitizedNote') }));
}

/* ---------- CSV / TSV ---------- */
function renderCsvView(doc, box) {
  addTextBanners(doc, box);
  const delim = doc.kind === 'tsv' ? '\t' : ',';
  if (doc.ui.mode === 'edit') {
    box.append(makeLiveTextarea(doc), el('p', { class: 'note-line foot-note', text: t('csvEditHint') }));
    doc._csvSummary = null;
    return;
  }
  if (!doc.text.trim()) {
    doc._csvSummary = null;
    box.append(el('p', { class: 'note-line', text: t('csvEmpty') }));
    return;
  }
  const { rows: rawRows, warnings } = parseDelimited(doc.text, delim);
  for (const w of warnings) {
    if (w === 'unterminated-quote') box.append(banner(t('csvWarn.unterminated-quote'), 'warn'));
  }
  if (!rawRows.length) {
    doc._csvSummary = null;
    box.append(el('p', { class: 'note-line', text: t('csvEmpty') }));
    return;
  }
  const rows = padRows(rawRows);
  const header = rows[0];
  const bodyRows = rows.slice(1);
  const q = doc.ui.search.trim().toLowerCase();

  let viewRows = bodyRows.map((r, i) => ({ r, n: i + 2 }));
  if (q) viewRows = viewRows.filter((x) => x.r.some((c) => String(c).toLowerCase().includes(q)));
  if (doc.ui.sortCol >= 0 && doc.ui.sortCol < header.length) {
    const col = doc.ui.sortCol;
    const dir = doc.ui.sortDir;
    viewRows.sort((a, b) => {
      const va = a.r[col] == null ? '' : String(a.r[col]);
      const vb = b.r[col] == null ? '' : String(b.r[col]);
      const na = va.replace(/,/g, '').trim();
      const nb = vb.replace(/,/g, '').trim();
      const bothNum = na !== '' && nb !== '' && Number.isFinite(Number(na)) && Number.isFinite(Number(nb));
      let cmp = bothNum
        ? Number(na) - Number(nb)
        : va.localeCompare(vb, lang === 'ko' ? 'ko' : 'en', { numeric: true, sensitivity: 'base' });
      if (cmp === 0) cmp = a.n - b.n;
      return cmp * dir;
    });
  }

  const thead = el('thead');
  const trh = el('tr');
  trh.append(el('th', { class: 'csv-rownum', attrs: { scope: 'col' }, text: t('csvRowNum') }));
  header.forEach((h, ci) => {
    const active = doc.ui.sortCol === ci;
    const th = el('th', { attrs: { scope: 'col', 'aria-sort': active ? (doc.ui.sortDir === 1 ? 'ascending' : 'descending') : 'none' } });
    th.append(el('button', {
      class: 'csv-th-btn',
      attrs: { type: 'button', title: t('csvSortHint'), 'data-col': ci },
      on: {
        click: () => {
          if (doc.ui.sortCol === ci) {
            if (doc.ui.sortDir === 1) doc.ui.sortDir = -1;
            else { doc.ui.sortCol = -1; doc.ui.sortDir = 1; }
          } else { doc.ui.sortCol = ci; doc.ui.sortDir = 1; }
          renderViewer();
        },
      },
    }, el('span', { text: h === '' ? `(col ${ci + 1})` : h }), el('span', { class: 'sort-ind', text: active ? (doc.ui.sortDir === 1 ? '▲' : '▼') : '↕' })));
    trh.append(th);
  });
  thead.append(trh);

  const tbody = el('tbody');
  const limit = Math.min(viewRows.length, doc.ui.showRows);
  for (let i = 0; i < limit; i++) {
    const { r, n } = viewRows[i];
    const tr = el('tr');
    tr.append(el('td', { class: 'csv-rownum', text: String(n) }));
    for (let ci = 0; ci < header.length; ci++) {
      const td = el('td');
      appendHighlighted(td, r[ci] == null ? '' : r[ci], q);
      tr.append(td);
    }
    tbody.append(tr);
  }
  const table = el('table', { class: 'csv-table' }, thead, tbody);
  box.append(el('div', { class: 'table-scroll' }, table));
  if (viewRows.length > limit) {
    box.append(el('div', { class: 'csv-footer' }, el('button', {
      class: 'btn small ghost',
      attrs: { type: 'button', id: 'btnCsvMore' },
      on: { click: () => { doc.ui.showRows += MAX_TABLE_ROWS_STEP; renderViewer(); } },
    }, t('csvMore'))));
  }
  if (!viewRows.length) box.append(el('p', { class: 'note-line', text: t('csvNoRows') }));
  doc._csvSummary = { rows: bodyRows.length, cols: header.length, shown: viewRows.length };
}

/* ---------- 자막 ---------- */
function renderSubtitleView(doc, box) {
  addTextBanners(doc, box);
  const isSub = !doc.subFailed && !!doc.cues;
  const sep = doc.kind === 'vtt' ? '.' : ',';

  if (doc.ui.mode === 'edit') {
    if (!isSub) {
      box.append(makeLiveTextarea(doc), el('p', { class: 'note-line', text: t('srtPlainText') }));
      return;
    }
    ensureCueDrafts(doc);
    box.append(el('p', { class: 'note-line foot-note', text: t('srtEditHint') }));
    const list = el('div', { class: 'cue-list' });
    doc.cues.forEach((cue, i) => {
      const ta = makeLiveTextarea(doc, {
        class: 'cue-textarea',
        value: cue.text,
        rows: 2,
        ariaLabel: t('srtEditTextAria', { n: i + 1 }),
        onInput: (v) => { cue.text = v; doc.edited = true; },
      });
      const startIn = el('input', {
        class: 'cue-time-input cue-start-input',
        attrs: { type: 'text', inputmode: 'numeric', spellcheck: 'false', autocomplete: 'off', 'aria-label': t('srtTimeStartAria', { n: i + 1 }), value: cue._si },
      });
      const endIn = el('input', {
        class: 'cue-time-input cue-end-input',
        attrs: { type: 'text', inputmode: 'numeric', spellcheck: 'false', autocomplete: 'off', 'aria-label': t('srtTimeEndAria', { n: i + 1 }), value: cue._ei },
      });
      const durEl = el('span', { class: 'cue-dur', text: t('srtDuration', { t: formatDuration(cue.end - cue.start) }) });
      const errEl = el('div', { class: 'cue-time-err', attrs: { role: 'note', hidden: true } });
      const card = el('div', { class: 'cue-card', attrs: { 'data-cue': String(i + 1) } });
      const syncState = () => {
        const st = cueDraftState(cue);
        startIn.classList.toggle('invalid', parseTimestamp(cue._si) == null);
        endIn.classList.toggle('invalid', parseTimestamp(cue._ei) == null);
        card.classList.toggle('invalid', !st.ok);
        if (st.ok) {
          cue.start = st.start;
          cue.end = st.end;
          errEl.textContent = '';
          errEl.hidden = true;
          durEl.textContent = t('srtDuration', { t: formatDuration(cue.end - cue.start) });
        } else {
          errEl.textContent = t(st.key, { n: i + 1 });
          errEl.hidden = false;
        }
      };
      startIn.addEventListener('input', () => { cue._si = startIn.value; doc.edited = true; syncState(); updateStatus(doc); });
      endIn.addEventListener('input', () => { cue._ei = endIn.value; doc.edited = true; syncState(); updateStatus(doc); });
      card.append(
        el('div', { class: 'cue-num', text: String(i + 1) }),
        el('div', { class: 'cue-body' },
          el('div', { class: 'cue-time cue-time-edit' }, startIn, el('span', { class: 'cue-arrow', text: '→' }), endIn, durEl),
          errEl,
          ta
        )
      );
      syncState();
      list.append(card);
    });
    box.append(list);
    doc._subSummary = { total: doc.cues.length, shown: doc.cues.length };
    return;
  }

  // 읽기 모드
  if (!isSub) {
    const pre = el('pre', { class: 'text-view', attrs: { tabindex: '0' } });
    pre.textContent = doc.text;
    box.append(el('p', { class: 'note-line', text: t('srtEmpty') }), pre);
    doc._subSummary = null;
    return;
  }
  for (const w of doc.subWarnings || []) {
    if (w.startsWith('bad-blocks:')) box.append(banner(t('srtParseWarn', { n: w.split(':')[1] }), 'warn'));
    if (w === 'end-before-start') box.append(banner(t('srtEndBeforeStart'), 'warn'));
  }
  const q = doc.ui.search.trim().toLowerCase();
  const cuesView = doc.cues.map((c, i) => ({ c, i })).filter(({ c }) => !q || String(c.text).toLowerCase().includes(q));
  if (!cuesView.length) box.append(el('p', { class: 'note-line', text: t('srtNoMatch') }));
  const list = el('div', { class: 'cue-list' });
  for (const { c, i } of cuesView) {
    const textDiv = el('div', { class: 'cue-text' });
    appendHighlighted(textDiv, c.text, q);
    list.append(el('div', { class: 'cue-card' },
      el('div', { class: 'cue-num', text: String(i + 1) }),
      el('div', { class: 'cue-body' },
        el('div', { class: 'cue-time' },
          el('span', { text: `${formatTimestamp(c.start, sep)} → ${formatTimestamp(c.end, sep)}` }),
          el('span', { class: 'cue-dur', text: t('srtDuration', { t: formatDuration(c.end - c.start) }) })
        ),
        textDiv
      )
    ));
  }
  box.append(list);
  doc._subSummary = { total: doc.cues.length, shown: cuesView.length };
}

/* ---------- JSON ---------- */
function renderJsonView(doc, box) {
  addTextBanners(doc, box);
  if (doc.ui.mode === 'edit') {
    box.append(makeLiveTextarea(doc), el('p', { class: 'note-line foot-note', text: t('jsonEditHint') }));
    doc._jsonValid = null;
    return;
  }
  const res = formatJson(doc.text);
  const row = el('div', { class: 'view-head-row' });
  if (res.ok) {
    row.append(badge(t('jsonValid'), 'ok', 'check'));
  } else {
    const err = res.error;
    const msg = err && err.line && err.column
      ? t('jsonErrorAt', { line: err.line, column: err.column, message: err.message })
      : t('jsonErrorNoPos');
    row.append(badge(t('jsonInvalid'), 'err', 'alert'), el('span', { class: 'note-line', text: msg }));
  }
  box.append(row);
  const src = res.ok ? res.text : doc.text;
  const pre = el('pre', { class: 'code-view', attrs: { tabindex: '0' } });
  renderTokens(pre, tokenizeJson(src));
  box.append(pre);
  doc._jsonValid = res.ok;
}

function formatJsonInEditor(doc) {
  const r = formatJson(doc.text);
  if (!r.ok) { toast(t('jsonFormatFailed')); return; }
  doc.text = r.text;
  doc.edited = doc.text !== doc.originalText;
  renderViewer();
  toast(t('jsonFormatted'));
}

/* ---------- XML ---------- */
function renderXmlView(doc, box) {
  addTextBanners(doc, box);
  if (doc.ui.mode === 'edit') {
    box.append(makeLiveTextarea(doc));
    return;
  }
  if (findDoctypeOrEntity(doc.text).found) {
    box.append(banner(t('xmlUnsafeEdited'), 'danger'));
    const preBad = el('pre', { class: 'code-view', attrs: { tabindex: '0' } });
    renderTokens(preBad, tokenizeMarkup(doc.text));
    box.append(preBad);
    return;
  }
  const p = parseXml(doc.text);
  if (p.ok) {
    const pretty = prettyXml(p.doc);
    box.append(el('div', { class: 'view-head-row' }, badge(t('xmlValid'), 'ok', 'check')));
    const pre = el('pre', { class: 'code-view', attrs: { tabindex: '0' } });
    renderTokens(pre, tokenizeMarkup(pretty));
    box.append(pre, el('p', { class: 'note-line foot-note', text: t('xmlPrettyNote') }));
  } else {
    box.append(el('div', { class: 'view-head-row' }, badge(t('xmlInvalid'), 'warn', 'alert')));
    const pre = el('pre', { class: 'code-view', attrs: { tabindex: '0' } });
    renderTokens(pre, tokenizeMarkup(doc.text));
    box.append(pre);
  }
  doc._xmlValid = p.ok;
}

/* ---------- YAML ---------- */
function renderYamlView(doc, box) {
  addTextBanners(doc, box);
  if (doc.ui.mode === 'edit') {
    box.append(makeLiveTextarea(doc), el('p', { class: 'note-line foot-note', text: t('yamlEditHint') }));
    return;
  }
  for (const w of yamlBasicCheck(doc.text)) {
    if (w.startsWith('tabs:')) box.append(banner(t('yamlTabWarn', { n: w.split(':')[1] }), 'warn'));
  }
  const pre = el('pre', { class: 'code-view wrap', attrs: { tabindex: '0' } });
  renderTokens(pre, tokenizeYaml(doc.text));
  box.append(pre, el('p', { class: 'note-line foot-note', text: t('yamlNote') }));
}

/* ---------- HTML ---------- */
function buildHtmlSrcdoc(html) {
  const clean = sanitizeHtmlFragment(html);
  return '<!doctype html><html><head><meta charset="utf-8">' +
    '<meta http-equiv="Content-Security-Policy" content="default-src \'none\'; img-src data:; style-src \'unsafe-inline\';">' +
    '<style>html{background:#fff;color:#222}body{margin:16px;font-family:system-ui,-apple-system,"Noto Sans KR",sans-serif;font-size:15px;line-height:1.6}img{max-width:100%;height:auto}table{border-collapse:collapse}td,th{padding:4px 8px;border:1px solid #ddd}</style>' +
    '</head><body>' + clean + '</body></html>';
}

function renderHtmlView(doc, box) {
  addTextBanners(doc, box);
  if (doc.ui.mode === 'edit') {
    box.append(makeLiveTextarea(doc), el('p', { class: 'note-line foot-note', text: t('htmlEditHint') }));
    return;
  }
  if (doc.ui.htmlTab === 'preview') {
    box.append(banner(t('htmlSandboxNote'), 'info'));
    if (!doc.text.trim()) { box.append(el('p', { class: 'note-line', text: t('htmlEmpty') })); return; }
    const iframe = el('iframe', {
      class: 'html-preview-frame',
      attrs: { sandbox: '', title: t('htmlPreviewTab'), referrerpolicy: 'no-referrer' },
    });
    iframe.setAttribute('sandbox', '');
    iframe.srcdoc = buildHtmlSrcdoc(doc.text);
    box.append(el('div', { class: 'html-frame-wrap', attrs: { id: 'htmlPreviewWrap' } }, iframe));
    return;
  }
  const info = doc.htmlInfo || scanHtmlActive(doc.text);
  const row = el('div', { class: 'view-head-row' });
  if (info.scripts > 0) row.append(badge(t('htmlScriptBadge', { n: info.scripts }), 'warn', 'shield'));
  if (info.events > 0) row.append(badge(t('htmlEventBadge', { n: info.events }), 'warn', 'shield'));
  if (row.childNodes.length) box.append(row);
  if (!doc.text.trim()) { box.append(el('p', { class: 'note-line', text: t('htmlEmpty') })); return; }
  const pre = el('pre', { class: 'code-view', attrs: { tabindex: '0' } });
  renderTokens(pre, tokenizeMarkup(doc.text));
  box.append(pre);
}

/* ---------- 이미지 (v3.1: 롱프레스·드래그 완벽 고정 + 확대 시 스크롤바로 이동) ---------- */
function renderImageView(doc, box) {
  addTextBanners(doc, box);
  if (doc.subtype === 'svg' && doc.svgInfo && doc.svgInfo.active) box.append(banner(t('imgSvgWarn'), 'warn'));
  const stage = el('div', { class: 'img-stage', attrs: { id: 'imgStage', draggable: 'false' } });
  const canvas = el('div', { class: 'img-canvas', attrs: { id: 'imgCanvas' } });
  const img = el('img', { class: 'img-el', attrs: { alt: doc.name, draggable: 'false' } });
  try { img.draggable = false; } catch (_) { /* noop */ }
  img.src = doc.image.url;
  img.addEventListener('error', () => {
    stage.replaceChildren(el('p', { class: 'note-line', text: t('imgDecodeFail') }));
  });
  canvas.append(img);
  stage.append(canvas);
  box.append(stage);

  // 브라우저 기본 이미지 끌어가기·선택·롱프레스 메뉴(사진 복사/저장) 원천 차단 → 사진 고정
  const blockNative = (e) => { e.preventDefault(); };
  img.addEventListener('dragstart', blockNative);
  stage.addEventListener('dragstart', blockNative);
  stage.addEventListener('contextmenu', blockNative);
  stage.addEventListener('selectstart', blockNative);

  // 확대(>100%) 시에만 스크롤 영역을 넓혀 스크롤바(상하·좌우)로 이동 — 100%에선 고정
  const layout = () => {
    if (!stage.isConnected) return;
    const z = Math.max(0.5, doc.ui.zoom || 1);
    const sw = Math.max(1, stage.clientWidth || 1);
    const sh = Math.max(1, stage.clientHeight || 1);
    img.style.maxWidth = `${sw}px`;
    img.style.maxHeight = `${sh}px`;
    canvas.style.width = `${Math.round(sw * Math.max(1, z))}px`;
    canvas.style.height = `${Math.round(sh * Math.max(1, z))}px`;
    img.style.transform = `scale(${z})`;
    stage.classList.toggle('zoomed', z > 1.001);
  };
  doc._imgLayout = layout;
  layout();
  requestAnimationFrame(layout);

  stage.addEventListener('wheel', (e) => {
    if (e.ctrlKey || e.metaKey) {
      e.preventDefault();
      // v3.5: 마우스 커서 아래 문서 좌표를 그대로 유지하며 확대·축소
      const r0 = stage.getBoundingClientRect();
      const fx = Math.max(r0.left + stage.clientLeft, Math.min(r0.left + stage.clientLeft + stage.clientWidth, e.clientX));
      const fy = Math.max(r0.top + stage.clientTop, Math.min(r0.top + stage.clientTop + stage.clientHeight, e.clientY));
      const anchor = captureZoomAnchor(doc, fx, fy);
      commitZoom(doc, clampZoom((doc.ui.zoom || 1) * (e.deltaY < 0 ? 1.1 : 1 / 1.1)), anchor);
      updateZoomLabel(doc);
    }
    // 일반 휠은 확대 시 스크롤바와 함께 자연스럽게 상하 스크롤
  }, { passive: false });

  // 마우스로 잡아끌기(확대 상태에서만) → 스크롤 위치 이동 · 터치는 네이티브 스크롤 그대로
  let drag = null;
  stage.addEventListener('pointerdown', (e) => {
    if (e.pointerType !== 'mouse' || e.button !== 0) return;
    if (doc._pinchActive || (doc.ui.zoom || 1) <= 1.001) return;
    drag = { x: e.clientX, y: e.clientY, sl: stage.scrollLeft, st: stage.scrollTop, id: e.pointerId };
    try { stage.setPointerCapture(e.pointerId); } catch (_) { /* noop */ }
    stage.classList.add('panning');
    e.preventDefault();
  });
  stage.addEventListener('pointermove', (e) => {
    if (!drag || doc._pinchActive) return;
    stage.scrollLeft = drag.sl - (e.clientX - drag.x);
    stage.scrollTop = drag.st - (e.clientY - drag.y);
  });
  const endDrag = () => {
    if (!drag) return;
    try { stage.releasePointerCapture(drag.id); } catch (_) { /* noop */ }
    drag = null;
    stage.classList.remove('panning');
  };
  stage.addEventListener('pointerup', endDrag);
  stage.addEventListener('pointercancel', endDrag);
  // 더블클릭/더블탭은 content 공통 제스처가 전체화면 몰입 모드로 처리(기존 확대 토글 제거)
}

/* ---------- PDF ---------- */
function renderPdfView(doc, box) {
  addTextBanners(doc, box);
  doc._pdfManyShown = false;
  const stage = el('div', { class: 'pdf-stage', attrs: { id: 'pdfStage' } },
    el('div', { class: 'pdf-loading' }, el('div', { class: 'spinner' }), el('span', { text: t('pdfLoading') })));
  const scroll = el('div', { class: 'pdf-scroll', attrs: { id: 'pdfScroll' } }, stage);
  box.append(scroll, el('p', { class: 'note-line pdf-foot-note foot-note', text: doc.ai ? t('aiNote') : t('pdfNote') }));
  doc._pdfEls = { scroll, stage };
  startPdf(doc);
}

async function startPdf(doc) {
  const sid = doc.sid;
  const elsRef = doc._pdfEls;
  if (!elsRef) return;
  const sess = new PdfSession({
    scrollEl: elsRef.scroll,
    stageEl: elsRef.stage,
    askPassword: (kind) => askPdfPassword(kind),
    onPageChange: (page, total) => {
      if (state.doc !== doc || doc.sid !== sid || doc.pdfSess !== sess) return;
      doc.pdfPage = page;
      doc.pdfTotal = total;
      if (total > LIMITS.PDF_MAX_PAGES && !doc._pdfManyShown) {
        doc._pdfManyShown = true;
        const content = document.getElementById('content');
        if (content) content.prepend(banner(t('pdfManyPages', { n: total }), 'info'));
      }
      updatePdfToolbar(doc);
      updateStatus(doc);
    },
    onZoomChange: (mul) => {
      if (state.doc !== doc || doc.sid !== sid || doc.pdfSess !== sess) return;
      doc.ui.zoom = clampPinch(mul);
      updateZoomLabel(doc);
    },
  });
  doc.pdfSess = sess;
  try {
    await sess.load(doc.bytes);
    if (state.doc !== doc || doc.sid !== sid || doc.pdfSess !== sess) { try { sess.destroy(); } catch (_) { /* noop */ } return; }
    doc.pdfPage = 1;
    doc.pdfTotal = sess.numPages;
    sess.zoomMul = doc.ui.zoom || 1;
    await sess.renderCurrent();
  } catch (e) {
    if (state.doc !== doc || doc.sid !== sid || doc.pdfSess !== sess) { try { sess.destroy(); } catch (_) { /* noop */ } return; }
    const err = toAppError(e, CODES.CORRUPT);
    if (doc._pdfEls === elsRef && elsRef.stage) {
      elsRef.stage.replaceChildren(el('div', { class: 'error-card' },
        el('div', { class: 'error-icon' }, icon('alert', 26)),
        el('p', { class: 'error-msg', text: t(err.key, err.params) }),
        el('span', { class: 'error-code', text: `${t('errorCodeLabel')} · ${err.code}` })
      ));
    }
  }
}

function askPdfPassword(kind) {
  return new Promise((resolve) => {
    const card = el('form', { class: 'modal-card', attrs: { role: 'dialog', 'aria-modal': 'true', 'aria-label': t('pdfPassTitle') } });
    const input = el('input', {
      class: 'input',
      attrs: { type: 'password', autocomplete: 'off', placeholder: t('pdfPassPlaceholder'), 'aria-label': t('pdfPassPlaceholder'), id: 'pdfPassInput' },
    });
    const btnRow = el('div', { class: 'sheet-actions' },
      el('button', { class: 'btn ghost', attrs: { type: 'button', id: 'pdfPassCancel' }, on: { click: () => done(null) } }, el('span', { text: t('cancelBtn') })),
      el('button', { class: 'btn primary', attrs: { type: 'submit', id: 'pdfPassSubmit' } }, el('span', { text: t('pdfPassOpen') }))
    );
    card.append(
      el('h3', { text: t('pdfPassTitle') }),
      ...(kind === 'wrong' ? [el('p', { class: 'modal-err', text: t('pdfPassWrong') })] : []),
      input,
      el('p', { text: t('pdfPassNote') }),
      btnRow
    );
    const backdrop = el('div', { class: 'modal-backdrop' }, card);
    let finished = false;
    function done(v) {
      if (finished) return;
      finished = true;
      backdrop.remove();
      document.removeEventListener('keydown', onKey, true);
      resolve(v);
    }
    function onKey(e) {
      if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); done(null); }
    }
    document.addEventListener('keydown', onKey, true);
    card.addEventListener('submit', (e) => { e.preventDefault(); done(input.value); });
    document.body.append(backdrop);
    setTimeout(() => { try { input.focus(); } catch (_) { /* noop */ } }, 30);
  });
}

/* ---------- ZIP ---------- */
function renderZipView(doc, box) {
  addTextBanners(doc, box);
  if (doc.ui.zipPreview != null) { renderZipPreview(doc, box); return; }
  const entries = doc.zip.entries;
  if (!entries.length) { box.append(el('p', { class: 'note-line', text: t('zipEmpty') })); return; }

  const table = el('table', { class: 'zip-table' });
  table.append(el('thead', {}, el('tr', {},
    el('th', { text: t('zipColName') }),
    el('th', { text: t('zipColSize') }),
    el('th', { text: t('zipColCompressed') }),
    el('th', { text: t('zipColRatio') }),
    el('th', { text: t('zipColDate') })
  )));
  const tbody = el('tbody');
  for (const e of entries) {
    const vk = zipEntryViewKind(e.name);
    const tr = el('tr');
    const nameCell = el('td');
    const iconName = e.isDir ? 'folder' : vk === 'image' ? 'image' : vk === 'nested-zip' ? 'archive' : vk === 'text' ? 'fileText' : 'file';
    if (e.isDir) {
      nameCell.append(el('span', { class: 'zip-entry-static' }, icon(iconName, 17), el('span', { class: 'zip-name', text: e.name })));
    } else {
      const btn = el('button', {
        class: 'zip-entry-btn',
        attrs: { type: 'button', title: t('zipTapToPreview'), 'data-entry': e.idx },
        on: { click: () => { doc.ui.zipPreview = e.idx; renderViewer(); } },
      }, icon(e.encrypted ? 'lock' : iconName, 17), el('span', { class: 'zip-name', text: e.name }));
      nameCell.append(btn);
    }
    if (e.encrypted) nameCell.append(el('span', { class: 'zip-sub', text: t('zipEncryptedBadge') }));
    else if (e.unsupported) nameCell.append(el('span', { class: 'zip-sub', text: t('zipNotSupportedBadge') }));
    else if (vk === 'nested-zip') nameCell.append(el('span', { class: 'zip-sub', text: 'ZIP' }));

    const ratio = zipRatio(e);
    const ratioTxt = e.isDir ? '—' : !isFinite(ratio) ? '∞' : `${ratio.toFixed(1)}:1`;
    tr.append(
      nameCell,
      el('td', { class: 'zip-meta', text: e.isDir ? '—' : formatBytes(e.uncompSize) }),
      el('td', { class: 'zip-meta', text: e.isDir ? '—' : formatBytes(e.compSize) }),
      el('td', { class: 'zip-meta', text: ratioTxt }),
      el('td', { class: 'zip-meta', text: e.date ? formatDosDate(e.date) : '—' })
    );
    tbody.append(tr);
  }
  table.append(tbody);
  box.append(el('div', { class: 'zip-table-wrap' }, table));
  doc._zipSummary = true;
}

function renderZipPreview(doc, box) {
  const entry = doc.zip.entries.find((e) => e.idx === doc.ui.zipPreview);
  if (!entry) { doc.ui.zipPreview = null; renderZipView(doc, box); return; }
  box.append(el('div', { class: 'zip-preview-head' },
    el('button', {
      class: 'btn small ghost',
      attrs: { type: 'button', id: 'btnZipBack' },
      on: { click: () => { doc.ui.zipPreview = null; renderViewer(); } },
    }, icon('arrowLeft', 16), el('span', { text: t('zipBackToList') })),
    el('span', { class: 'zip-preview-name', text: entry.name }),
    el('span', { class: 'zip-meta', text: `${formatBytes(entry.uncompSize)}${entry.date ? ' · ' + formatDosDate(entry.date) : ''}` })
  ));

  const vk = zipEntryViewKind(entry.name);
  if (entry.encrypted) { box.append(banner(t('zipEncrypted'), 'danger')); return; }
  if (entry.unsupported) { box.append(banner(t('zip.unsupportedMethod'), 'danger')); return; }
  if (vk === 'nested-zip') { box.append(banner(t('zipNested'), 'info')); return; }
  if (vk === 'other') { box.append(banner(t('zipEntryUnsupported'), 'info')); return; }
  if (entry.uncompSize > ZIP_PREVIEW_TEXT_LIMIT) { box.append(banner(t('zipEntryTooBig'), 'warn')); return; }

  let data;
  try {
    data = extractEntry(doc.bytes, entry);
  } catch (e) {
    const err = toAppError(e, CODES.CORRUPT);
    box.append(banner(`${t(err.key, err.params)} (${err.code})`, 'danger'));
    return;
  }

  if (vk === 'text') {
    const det = detectEncoding(data);
    const dec = decodeBytes(data, det.encoding);
    const row = el('div', { class: 'view-head-row' },
      badge(t('zipEntryTextInfo', { size: formatBytes(data.length), enc: encShort(det.encoding) }), 'info'));
    if (dec.replacements > 0) row.append(badge(`U+FFFD × ${dec.replacements}`, 'warn'));
    box.append(row);
    const pre = el('pre', { class: 'text-view', attrs: { tabindex: '0' } });
    pre.textContent = dec.text;
    box.append(pre);
    return;
  }

  // 이미지 항목
  const ext = extOf(entry.name);
  const sub = ext === 'jpg' || ext === 'jpeg' ? 'jpeg' : ext;
  if (ext === 'svg') {
    const txt = new TextDecoder('utf-8').decode(data);
    if (findDoctypeOrEntity(txt).found) { box.append(banner(t('err.doctype'), 'danger')); return; }
    const info = inspectSvg(txt);
    if (info.active) box.append(banner(t('imgSvgWarn'), 'warn'));
  } else {
    const info = readImageSize(data, sub);
    if (info && info.width && info.height && info.width * info.height > LIMITS.MAX_IMAGE_PIXELS) {
      box.append(banner(t('err.DVE-101'), 'warn'));
      return;
    }
  }
  const cacheKey = `entry:${entry.idx}`;
  if (!doc._blobCache) doc._blobCache = new Map();
  let url = doc._blobCache.get(cacheKey);
  if (!url) { url = makeBlobUrl(new Blob([data], { type: imageMime(sub, ext) })); doc._blobCache.set(cacheKey, url); }
  const img = el('img', { class: 'zip-preview-img', attrs: { alt: entry.name } });
  img.src = url;
  img.addEventListener('error', () => { img.replaceWith(el('p', { class: 'note-line', text: t('imgDecodeFail') })); });
  box.append(el('div', { class: 'zip-preview-img-wrap' }, img));
}

/* ============================== Phase 2: 오피스 · 한글 · AI ============================== */
function officeMetaRow(doc, box, badges) {
  const row = el('div', { class: 'view-head-row office-head' });
  if (doc.office && doc.office.hasMacros) row.append(badge(t('officeMacroBlocked'), 'warn', 'shield'));
  if (doc.office && doc.office.activeBlocked) row.append(badge(t('officeActiveBlocked'), 'warn', 'shield'));
  for (const b of badges) if (b) row.append(b);
  if (row.childNodes.length) box.append(row);
}

function buildOfficeTable(rows, opts = {}) {
  const safeRows = (rows || []).map((r) => (Array.isArray(r) ? r.map((c) => (c == null ? '' : String(c))) : []));
  if (!safeRows.length) return el('p', { class: 'note-line', text: t('officeEmpty') });
  const maxCols = Math.max(1, ...safeRows.map((r) => r.length));
  const table = el('table', { class: `office-table${opts.className ? ' ' + opts.className : ''}` });
  const thead = el('thead');
  const hrow = el('tr');
  if (opts.rowNum) hrow.append(el('th', { class: 'csv-rownum', attrs: { scope: 'col' }, text: t('officeXlsxRowNum') }));
  for (let c = 0; c < maxCols; c++) {
    hrow.append(el('th', { attrs: { scope: 'col' }, text: safeRows[0][c] == null ? '' : safeRows[0][c] }));
  }
  thead.append(hrow);
  table.append(thead);
  const tbody = el('tbody');
  for (let r = 1; r < safeRows.length; r++) {
    const tr = el('tr');
    if (opts.rowNum) tr.append(el('td', { class: 'csv-rownum', text: String(r + 1) }));
    for (let c = 0; c < maxCols; c++) {
      const v = safeRows[r][c] == null ? '' : safeRows[r][c];
      const td = el('td', { text: '' });
      td.textContent = v;
      tr.append(td);
    }
    tbody.append(tr);
  }
  table.append(tbody);
  return el('div', { class: 'table-scroll office-table-wrap' }, table);
}

function officeImageEl(im, cls = 'office-img') {
  const img = el('img', { class: cls, attrs: { alt: im.alt || '' } });
  img.src = im.url;
  img.addEventListener('error', () => { img.replaceWith(el('span', { class: 'note-line', text: t('imageBlocked') })); }, { once: true });
  return img;
}

function findOfficeImage(doc, key) {
  const arr = doc.office && doc.office.images ? doc.office.images : [];
  return arr.find((im) => im && im.key === key) || null;
}

function appendOfficeBlocks(doc, container, blocks) {
  let ti = 0;
  for (const b of blocks || []) {
    if (b.type === 'p') {
      container.append(el('p', { class: 'office-p', text: b.text }));
    } else if (b.type === 'table') {
      ti++;
      container.append(el('div', { class: 'office-block-label', text: t('officeTableLabel', { n: ti }) }), buildOfficeTable(b.rows));
    } else if (b.type === 'image') {
      const im = findOfficeImage(doc, b.imageKey);
      if (im) container.append(el('div', { class: 'office-img-wrap' }, officeImageEl(im)));
    }
  }
}

/* ---------- Phase 3: Word(.docx) — 페이지 보기(docx-preview) / 간편 읽기(mammoth) 두 탭 ---------- */
function renderDocxView(doc, box) {
  addTextBanners(doc, box);
  const off = doc.office || {};
  // v3.3: '문단 61 · 표 5 · 그림 1' 요약 배지 삭제(하단 상태바에만 유지) · 안전 경고 배지는 그대로
  officeMetaRow(doc, box, [
    (off.warnings > 0 ? badge(t('officeWarnings', { n: off.warnings }), 'warn') : null),
    (off.stripped > 0 ? badge(t('officeContentStripped', { n: off.stripped }), 'warn', 'shield') : null),
  ]);
  // v3.3: [페이지 보기 | 간편 읽기] 탭은 buildToolbar()에서 툴바 가운데로 이동 · 'A4 페이지 보기' 배지 삭제
  if (doc.ui.docxTab === 'page') {
    if (doc.ui.docxFallback) {
      box.append(el('p', { class: 'note-line', attrs: { id: 'docxPageFallbackNote' }, text: t('docxPageFallback') }));
      renderDocxSimple(doc, box);
      return;
    }
    const host = el('div', { class: 'docx-page-host', attrs: { id: 'docxPageHost' } });
    host.append(el('p', { class: 'note-line docx-page-loading', attrs: { id: 'docxPageLoading' }, text: t('docxPageLoading') }));
    const view = el('div', { class: 'docx-page-view', attrs: { id: 'docxPageView' } }, host);
    box.append(
      view,
      el('p', { class: 'note-line page-info-note foot-note', attrs: { id: 'docxPageNote' }, text: t('docxPageNote') })
    );
    doc._docxBodyHost = host;
    doc._docxPageView = view;
    return;
  }
  renderDocxSimple(doc, box);
}

function renderDocxSimple(doc, box) {
  const off = doc.office || {};
  const html = off.html || '';
  const plain = html.replace(/<[^>]*>/g, '').replace(/&nbsp;/g, ' ').trim();
  if (!html.trim() || (plain === '' && !/<img\b/i.test(html))) {
    box.append(el('p', { class: 'note-line', text: t('officeDocxEmpty') }));
    return;
  }
  const wrap = el('div', { class: 'md-preview office-preview docx-preview' });
  wrap.innerHTML = html; // mammoth 결과를 DOMPurify로 정화한 HTML만 삽입
  attachLinkHandler(wrap);
  box.append(wrap, el('p', { class: 'note-line foot-note', text: t('officeDocxNote') }));
}

async function startDocxPage(doc) {
  const host = doc._docxBodyHost;
  if (!host || !doc.office || !doc.office.safeZip) return;
  const sid = doc.sid;
  doc._docxPage = null;
  disconnectFitObserver(doc, 'docx');
  try {
    const styleHost = el('div', { class: 'docx-page-stylehost', attrs: { hidden: '', 'aria-hidden': 'true' } });
    const bodyHost = el('div', { class: 'docx-page-body', attrs: { id: 'docxPageBody' } });
    const scaler = el('div', { class: 'docx-page-scaler', attrs: { id: 'docxPageScaler' } }, bodyHost);
    const holder = el('div', { class: 'docx-page-holder', attrs: { id: 'docxPageHolder' } }, scaler);
    host.replaceChildren(styleHost, holder);
    const res = await renderDocxPage(doc.office.safeZip, bodyHost, styleHost);
    if (!state.doc || state.doc.sid !== sid) return; // 다른 문서로 이동함
    if (!res.ok || !res.pages) {
      doc.ui.docxFallback = true;
      renderViewer();
      return;
    }
    doc._docxPage = { styleHost, bodyHost, holder, scaler, pages: res.pages, css: res.css };
    attachLinkHandler(bodyHost);
    layoutDocxPage(doc);
    // v3.3: 그림이 늦게 디코딩되며 폭이 바뀌면 다시 화면 폭에 맞춘다
    for (const img of Array.from(bodyHost.querySelectorAll('img'))) {
      if (!img.complete) img.addEventListener('load', () => { if (state.doc === doc && doc._docxPage) layoutDocxPage(doc); }, { once: true });
    }
    if (document.fonts && document.fonts.ready) document.fonts.ready.then(() => { if (state.doc === doc && doc._docxPage) layoutDocxPage(doc); });
  } catch (e) {
    if (!state.doc || state.doc.sid !== sid) return;
    doc._docxPage = null;
    doc.ui.docxFallback = true;
    renderViewer();
  }
}

/* v3.3: 화면 폭·세로 스크롤바가 바뀌어도(기기 WebView 포함) 항상 "딱 맞는 폭"으로 다시 계산 */
function disconnectFitObserver(doc, which) {
  if (!doc) return;
  if (which === 'docx' && doc._docxRO) {
    try { doc._docxRO.disconnect(); } catch (_) { /* noop */ }
    doc._docxRO = null; doc._docxROView = null;
  }
  if (which === 'hwp' && doc._hwpRO) {
    try { doc._hwpRO.disconnect(); } catch (_) { /* noop */ }
    doc._hwpRO = null; doc._hwpROView = null;
  }
}
function ensureFitObserver(doc, which, view, relayout) {
  if (typeof ResizeObserver === 'undefined') return;
  const key = which === 'docx' ? '_docxRO' : '_hwpRO';
  const viewKey = which === 'docx' ? '_docxROView' : '_hwpROView';
  if (doc[key] && doc[viewKey] === view) return;
  disconnectFitObserver(doc, which);
  doc[viewKey] = view;
  doc[key] = new ResizeObserver(() => {
    if (state.doc !== doc || doc[viewKey] !== view || !view.isConnected) return;
    relayout();
  });
  doc[key].observe(view);
}

/** docx-preview 페이지 묶음을 화면 폭에 맞게 축소(확대/축소 공통) — v3.3: 좌우 잘림 0 보장 */
function layoutDocxPage(doc) {
  const p = doc._docxPage;
  const view = doc._docxPageView;
  if (!p || !view || !view.isConnected) return;
  const wrapper = p.bodyHost.querySelector('.docx-wrapper');
  if (!wrapper) return;
  p.scaler.style.width = '';
  p.scaler.style.transform = 'none';
  const naturalW = Math.max(1, Math.ceil(wrapper.scrollWidth));
  const naturalH = Math.max(1, Math.ceil(wrapper.scrollHeight));
  const vcs = getComputedStyle(view);
  const padX = (parseFloat(vcs.paddingLeft) || 0) + (parseFloat(vcs.paddingRight) || 0);
  // 지금 실제로 보이는 폭(세로 스크롤바가 차지한 폭을 뺀 clientWidth)을 그대로 사용한다
  const avail = Math.max(160, Math.floor(view.clientWidth - padX));
  const fit = Math.min(1, avail / naturalW);
  const zoom = doc.ui.zoom || 1;
  const raw = fit * zoom;
  const scale = Math.max(0.1, raw);
  p.scaler.style.width = naturalW + 'px';
  p.scaler.style.transformOrigin = 'top left';
  p.scaler.style.transform = `scale(${scale})`;
  const rawW = naturalW * scale;
  // 기본 배율(줌 ≤ 100%)에서는 픽셀 반올림으로도 화면 폭을 넘지 않게 내림(좌우 잘림 0)
  const fitsWidth = raw <= fit + 1e-6;
  const hw = fitsWidth ? Math.min(avail, Math.floor(rawW)) : Math.round(rawW);
  p.holder.style.width = Math.max(1, hw) + 'px';
  p.holder.style.height = Math.round(naturalH * scale) + 'px';
  if (fitsWidth) { try { view.scrollLeft = 0; } catch (_) { /* noop */ } }
  doc._docxScale = scale;
  doc._docxNatural = { w: naturalW, h: naturalH };
  ensureFitObserver(doc, 'docx', view, () => layoutDocxPage(doc));
  // 스크롤바가 생기거나 사라져 보이는 폭이 바뀌면 한 프레임 뒤 한 번 더 맞춘다
  if (!doc._docxFitQueued) {
    doc._docxFitQueued = true;
    requestAnimationFrame(() => {
      doc._docxFitQueued = false;
      if (state.doc !== doc || doc._docxPage !== p || !view.isConnected) return;
      const cs2 = getComputedStyle(view);
      const pad2 = (parseFloat(cs2.paddingLeft) || 0) + (parseFloat(cs2.paddingRight) || 0);
      const avail2 = Math.max(160, Math.floor(view.clientWidth - pad2));
      if (Math.abs(avail2 - avail) > 0.5) layoutDocxPage(doc);
    });
  }
}

function renderXlsxView(doc, box) {
  addTextBanners(doc, box);
  const off = doc.office || { sheets: [] };
  const sheets = Array.isArray(off.sheets) ? off.sheets : [];
  if (!sheets.length) { box.append(el('p', { class: 'note-line', text: t('officeEmpty') })); return; }
  if (doc.ui.activeSheet < 0 || doc.ui.activeSheet >= sheets.length) doc.ui.activeSheet = 0;
  const sh = sheets[doc.ui.activeSheet];
  officeMetaRow(doc, box, [
    badge(t('officeXlsxSummary', { n: sheets.length, f: off.formulaCount || 0 }), 'info'),
    (sh.truncated ? badge(t('officeXlsxTruncated', { rows: Math.min(sh.totalRows, 2000), cols: Math.min(sh.totalCols, 100) }), 'warn') : null),
  ]);
  if (sheets.length > 1) {
    const tabs = el('div', { class: 'seg office-sheet-tabs', attrs: { role: 'tablist', 'aria-label': t('officeSheetTabsAria') } });
    sheets.forEach((s, i) => {
      const active = i === doc.ui.activeSheet;
      tabs.append(el('button', {
        class: `seg-btn${active ? ' active' : ''}`,
        attrs: { type: 'button', role: 'tab', 'aria-selected': active ? 'true' : 'false', 'data-sheet': String(i) },
        on: { click: () => { if (i !== doc.ui.activeSheet) { doc.ui.activeSheet = i; doc.ui.showRows = MAX_TABLE_ROWS_STEP; renderViewer(); } } },
      }, el('span', { text: s.name })));
    });
    box.append(tabs);
  }
  const rows = Array.isArray(sh.rows) ? sh.rows : [];
  if (!rows.length) {
    doc._xlsxSummary = { sheets: sheets.length, active: sh.name, rows: 0, cols: 0, shown: 0 };
    box.append(el('p', { class: 'note-line', text: t('officeXlsxEmpty') }));
    return;
  }
  const maxCols = Math.max(1, ...rows.map((r) => r.length));
  const limit = Math.min(rows.length, doc.ui.showRows);
  const viewRows = rows.slice(0, limit);
  const table = el('table', { class: 'office-table xlsx-table' });
  const thead = el('thead');
  const hrow = el('tr');
  hrow.append(el('th', { class: 'csv-rownum', attrs: { scope: 'col' }, text: t('officeXlsxRowNum') }));
  for (let c = 0; c < maxCols; c++) hrow.append(el('th', { attrs: { scope: 'col' }, text: rows[0][c] == null ? '' : rows[0][c] }));
  thead.append(hrow);
  table.append(thead);
  const tbody = el('tbody');
  for (let r = 1; r < viewRows.length; r++) {
    const tr = el('tr');
    tr.append(el('td', { class: 'csv-rownum', text: String(r + 1) }));
    for (let c = 0; c < maxCols; c++) {
      const td = el('td');
      td.textContent = viewRows[r][c] == null ? '' : viewRows[r][c];
      tr.append(td);
    }
    tbody.append(tr);
  }
  table.append(tbody);
  box.append(el('div', { class: 'table-scroll office-table-wrap' }, table));
  if (rows.length > limit) {
    box.append(el('div', { class: 'csv-footer' }, el('button', {
      class: 'btn small ghost', attrs: { type: 'button', id: 'btnSheetMore' },
      on: { click: () => { doc.ui.showRows += MAX_TABLE_ROWS_STEP; renderViewer(); } },
    }, t('csvMore'))));
  }
  doc._xlsxSummary = { sheets: sheets.length, active: sh.name, rows: Math.max(0, rows.length - 1), cols: maxCols, shown: Math.max(0, viewRows.length - 1) };
}

function renderPptxView(doc, box) {
  addTextBanners(doc, box);
  const off = doc.office || { slides: [] };
  const slides = Array.isArray(off.slides) ? off.slides : [];
  officeMetaRow(doc, box, [badge(t('officePptxSummary', { n: slides.length }), 'info')]);
  if (!slides.length) { box.append(el('p', { class: 'note-line', text: t('officeEmpty') })); return; }
  const wrap = el('div', { class: 'pptx-view' });
  for (const s of slides) {
    const card = el('article', { class: 'slide-card', attrs: { 'data-slide': String(s.num) } });
    const head = el('div', { class: 'slide-head' }, badge(t('slideLabel', { n: s.num }), 'info'));
    if (s.title) head.append(el('h3', { class: 'slide-title', text: s.title }));
    card.append(head);
    const body = el('div', { class: 'slide-body' });
    let any = false;
    for (const p of s.paragraphs || []) {
      any = true;
      const cls = p.bullet ? 'slide-p slide-bullet' : 'slide-p';
      const prefix = p.bullet ? '• ' : '';
      const pEl = el('p', { class: cls, text: prefix + p.text });
      if (p.level) pEl.style.marginLeft = `${Math.min(6, p.level) * 14}px`;
      body.append(pEl);
    }
    for (const rows of s.tables || []) {
      any = true;
      body.append(buildOfficeTable(rows, { className: 'slide-table' }));
    }
    if (s.images && s.images.length) {
      any = true;
      const grid = el('div', { class: 'slide-images' });
      for (const ref of s.images) {
        const im = findOfficeImage(doc, ref.key);
        if (im) grid.append(officeImageEl(im, 'slide-img'));
      }
      if (grid.childNodes.length) body.append(grid);
    }
    if (!any) body.append(el('p', { class: 'note-line', text: t('slideEmpty') }));
    card.append(body);
    if (s.notes) card.append(el('div', { class: 'slide-notes' }, el('span', { class: 'slide-notes-label', text: t('slideNotes') }), el('p', { class: 'slide-notes-text', text: s.notes })));
    wrap.append(card);
  }
  box.append(wrap, el('p', { class: 'note-line foot-note', text: t('officePreviewNote') }));
}

function renderHwpxView(doc, box) {
  addTextBanners(doc, box);
  const off = doc.office || { blocks: [] };
  officeMetaRow(doc, box, [badge(t('officeHwpxSummary', { p: off.paragraphs || 0, t: off.tables || 0, i: off.imagesCount || 0 }), 'info')]);
  if (!off.blocks || !off.blocks.length) {
    box.append(el('p', { class: 'note-line', text: t('officeEmpty') }));
    return;
  }
  const wrap = el('div', { class: 'office-preview hwpx-preview' });
  appendOfficeBlocks(doc, wrap, off.blocks);
  box.append(wrap, el('p', { class: 'note-line foot-note', text: t('officePreviewNote') }));
}

/* ---------- Phase 3: 한글(HWP 5.0) — A4 페이지 보기 / 1쪽 원본 사진(PrvImage) / 간편 읽기 ---------- */
const HWP_LINE_STYLE = {
  0: 'none', 1: 'solid', 2: 'dashed', 3: 'dotted', 4: 'dashed', 5: 'dashed', 6: 'dotted',
  7: 'double', 8: 'double', 9: 'double', 10: 'double', 11: 'solid', 12: 'solid', 13: 'double', 14: 'double', 15: 'double', 16: 'double',
};
const HWP_BORDER_MM = [0.1, 0.12, 0.15, 0.2, 0.25, 0.3, 0.4, 0.5, 0.6, 0.7, 1.0, 1.5, 2.0, 3.0, 4.0, 5.0];

function hwpPt(v) { return Number(v || 0) / HWPUNIT_PER_PT; }
function hwpColor(ref) {
  const n = Number(ref || 0) & 0xFFFFFF;
  return `rgb(${n & 0xFF}, ${(n >> 8) & 0xFF}, ${(n >> 16) & 0xFF})`;
}
function hwpAlignCss(a) {
  if (a === 1) return 'left';
  if (a === 2) return 'right';
  if (a === 3) return 'center';
  return 'justify';
}
function applyStyle(node, styles) {
  for (const [k, v] of Object.entries(styles || {})) {
    if (v == null || v === '') continue;
    try { node.style[k] = String(v); } catch (_) { /* 알 수 없는 속성은 무시 */ }
  }
  return node;
}
function hwpBorderCss(bf, side) {
  if (!bf) return '1px solid #9aa3b8';
  const s = bf[side];
  if (!s || !s.type) return 'none';
  const st = HWP_LINE_STYLE[s.type] || 'solid';
  if (st === 'none') return 'none';
  const mm = HWP_BORDER_MM[s.width] != null ? HWP_BORDER_MM[s.width] : 0.1;
  const pt = Math.max(0.4, mm * 2.835);
  return `${pt.toFixed(2)}pt ${st} ${hwpColor(s.color)}`;
}
function hwpFontFamily(doc, cs) {
  const lay = doc.hwpLayout || {};
  const fonts = lay.fonts || [];
  const counts = lay.fontCounts || [];
  const ko = counts[1] || 0;
  const en = ko + (counts[2] || 0);
  const nameKo = fonts[cs.fontId && cs.fontId[0] != null ? cs.fontId[0] : -1] || '';
  const nameEn = fonts[en + (cs.fontId && cs.fontId[1] != null ? cs.fontId[1] : -1)] || nameKo;
  const name = nameEn || nameKo || '';
  if (!name) return '';
  const clean = String(name).replace(/["'\\;{}<>]/g, '').trim();
  if (!clean) return '';
  return `"${clean}", "Malgun Gothic", sans-serif`;
}
function hwpCharStyle(doc, sIdx) {
  const lay = doc.hwpLayout || {};
  const cs = (lay.charShapes || [])[sIdx] || null;
  if (!cs) return { fontSize: '10pt' };
  const ratio = (cs.fontRatio && cs.fontRatio[0]) || 100;
  const scale = (cs.fontScale && cs.fontScale[0]) || 100;
  const size = Math.max(4, (cs.baseSize / 100) * (ratio / 100) * (scale / 100));
  const st = { fontSize: `${size.toFixed(1)}pt`, color: hwpColor(cs.color) };
  if (cs.bold) st.fontWeight = '700';
  if (cs.italic) st.fontStyle = 'italic';
  if (cs.underline && cs.strike) st.textDecoration = 'underline line-through';
  else if (cs.underline) st.textDecoration = 'underline';
  else if (cs.strike) st.textDecoration = 'line-through';
  const fam = hwpFontFamily(doc, cs);
  if (fam) st.fontFamily = fam;
  return st;
}
function hwpAppendRuns(doc, runs, parent) {
  for (const r of runs || []) {
    if (!r || !r.t) continue;
    const span = document.createElement('span');
    span.textContent = r.t; // 텍스트는 textContent로만 삽입 (innerHTML 0)
    applyStyle(span, hwpCharStyle(doc, r.s));
    parent.append(span);
  }
  return parent;
}

function buildHwpTable(doc, it, borderFills) {
  const table = el('table', { class: 'hwp-table' });
  applyStyle(table, { top: `${hwpPt(it.y)}pt`, left: `${hwpPt(it.x)}pt`, width: `${hwpPt(it.w)}pt` });
  const colgroup = document.createElement('colgroup');
  for (const w of it.colWidths || []) {
    const c = document.createElement('col');
    applyStyle(c, { width: `${hwpPt(w)}pt` });
    colgroup.append(c);
  }
  table.append(colgroup);
  for (let r = 0; r < (it.rows || []).length; r++) {
    const tr = document.createElement('tr');
    applyStyle(tr, { height: `${hwpPt((it.rowHeights && it.rowHeights[r]) || 1000)}pt` });
    for (const cell of it.rows[r] || []) {
      const td = document.createElement('td');
      if (cell.colSpan > 1) td.setAttribute('colspan', String(cell.colSpan));
      if (cell.rowSpan > 1) td.setAttribute('rowspan', String(cell.rowSpan));
      let bf = borderFills[cell.bf] || null;
      if (!bf && it.borderFillID) bf = borderFills[it.borderFillID - 1] || null;
      const pad = cell.pad || [0, 0, 0, 0];
      applyStyle(td, {
        borderTop: hwpBorderCss(bf, 'top'), borderRight: hwpBorderCss(bf, 'right'),
        borderBottom: hwpBorderCss(bf, 'bottom'), borderLeft: hwpBorderCss(bf, 'left'),
        backgroundColor: bf && bf.bg != null ? hwpColor(bf.bg) : 'transparent',
        padding: `${hwpPt(pad[1])}pt ${hwpPt(pad[2])}pt ${hwpPt(pad[3])}pt ${hwpPt(pad[0])}pt`,
      });
      for (const para of cell.paras || []) {
        for (const ln of para.lines || []) {
          const lineDiv = document.createElement('div');
          lineDiv.className = 'hwp-cell-line';
          applyStyle(lineDiv, { textAlign: hwpAlignCss(para.align) });
          hwpAppendRuns(doc, ln.runs, lineDiv);
          td.append(lineDiv);
        }
      }
      tr.append(td);
    }
    table.append(tr);
  }
  return table;
}

function buildHwpPages(doc, lay) {
  const S = lay.pageDef || { w: 59528, h: 84188, ml: 2835, mr: 2835, mt: 2835, mb: 2835 };
  const borderFills = lay.borderFills || [];
  const pagesEl = el('div', { class: 'hwp-pages', attrs: { id: 'hwpPages' } });
  (lay.pages || []).forEach((pg, pi) => {
    let maxBottom = 0;
    for (const it of pg.items) maxBottom = Math.max(maxBottom, (it.y || 0) + (it.h || 0));
    const textW = Math.max(1000, S.w - S.ml - S.mr);
    const contentH = Math.max(S.h - S.mt - S.mb, maxBottom);
    const pageH = Math.max(S.h, contentH + S.mt + S.mb);
    const page = el('div', { class: 'hwp-page', attrs: { 'data-page': String(pi + 1) } });
    applyStyle(page, {
      width: `${hwpPt(S.w)}pt`, height: `${hwpPt(pageH)}pt`,
      padding: `${hwpPt(S.mt)}pt ${hwpPt(S.mr)}pt ${hwpPt(S.mb)}pt ${hwpPt(S.ml)}pt`,
    });
    const body = el('div', { class: 'hwp-page-body' });
    applyStyle(body, { width: `${hwpPt(textW)}pt`, height: `${hwpPt(contentH)}pt` });
    for (const it of pg.items) {
      if (it.kind === 'line') {
        const line = el('div', { class: 'hwp-line' });
        applyStyle(line, {
          top: `${hwpPt(it.y)}pt`, left: `${hwpPt(it.x)}pt`, width: `${hwpPt(Math.max(100, it.w))}pt`,
          height: `${hwpPt(it.h)}pt`, lineHeight: `${hwpPt(it.h)}pt`, textAlign: hwpAlignCss(it.align),
        });
        hwpAppendRuns(doc, it.runs, line);
        body.append(line);
      } else if (it.kind === 'table') {
        body.append(buildHwpTable(doc, it, borderFills));
      } else if (it.kind === 'image') {
        const im = findOfficeImage(doc, it.key);
        const box2 = el('div', { class: 'hwp-img-item' });
        applyStyle(box2, { top: `${hwpPt(it.y)}pt`, left: `${hwpPt(it.x)}pt`, width: `${hwpPt(it.w)}pt`, height: `${hwpPt(it.h)}pt` });
        if (im && im.url) {
          const img = el('img', { attrs: { alt: '', src: im.url } });
          applyStyle(img, { width: '100%', height: '100%' });
          img.addEventListener('error', () => { box2.replaceChildren(el('span', { class: 'note-line', text: t('imageBlocked') })); }, { once: true });
          box2.append(img);
        }
        body.append(box2);
      }
    }
    page.append(body);
    pagesEl.append(page);
  });
  return pagesEl;
}

function layoutHwpPage(doc) {
  const hp = doc._hwpPages;
  if (!hp || !hp.view || !hp.view.isConnected) return;
  const pagesEl = hp.pagesEl;
  pagesEl.style.transform = 'none';
  const first = pagesEl.firstElementChild;
  if (!first) return;
  const naturalW = Math.max(1, Math.ceil(first.offsetWidth || pagesEl.scrollWidth || 1));
  const naturalH = Math.max(1, Math.ceil(pagesEl.scrollHeight || first.offsetHeight || 1));
  const vcs = getComputedStyle(hp.view);
  const padX = (parseFloat(vcs.paddingLeft) || 0) + (parseFloat(vcs.paddingRight) || 0);
  // v3.3: 지금 실제로 보이는 폭(세로 스크롤바 제외) 그대로 사용 — 좌우 잘림 0
  const avail = Math.max(160, Math.floor(hp.view.clientWidth - padX));
  const fit = Math.min(1, avail / naturalW);
  const zoom = doc.ui.zoom || 1;
  const raw = fit * zoom;
  const scale = Math.max(0.1, raw);
  pagesEl.style.width = naturalW + 'px';
  pagesEl.style.transformOrigin = 'top left';
  pagesEl.style.transform = `scale(${scale})`;
  if (hp.holder) {
    const rawW = naturalW * scale;
    const fitsWidth = raw <= fit + 1e-6;
    const hw = fitsWidth ? Math.min(avail, Math.floor(rawW)) : Math.round(rawW);
    hp.holder.style.width = Math.max(1, hw) + 'px';
    hp.holder.style.height = Math.round(naturalH * scale) + 'px';
    if (fitsWidth) { try { hp.view.scrollLeft = 0; } catch (_) { /* noop */ } }
  }
  doc._hwpScale = scale;
  ensureFitObserver(doc, 'hwp', hp.view, () => layoutHwpPage(doc));
  if (!doc._hwpFitQueued) {
    doc._hwpFitQueued = true;
    requestAnimationFrame(() => {
      doc._hwpFitQueued = false;
      if (state.doc !== doc || doc._hwpPages !== hp || !hp.view.isConnected) return;
      const cs2 = getComputedStyle(hp.view);
      const pad2 = (parseFloat(cs2.paddingLeft) || 0) + (parseFloat(cs2.paddingRight) || 0);
      const avail2 = Math.max(160, Math.floor(hp.view.clientWidth - pad2));
      if (Math.abs(avail2 - avail) > 0.5) layoutHwpPage(doc);
    });
  }
}

function renderHwpSimple(doc, box) {
  const off = doc.office || { blocks: [] };
  if (!off.blocks || !off.blocks.length) {
    box.append(el('p', { class: 'note-line', text: t('officeEmpty') }));
    return;
  }
  const wrap = el('div', { class: 'office-preview hwp-preview' });
  appendOfficeBlocks(doc, wrap, off.blocks);
  box.append(wrap, el('p', { class: 'note-line foot-note', text: t('officeHwpNote') }));
}

function renderHwpPrvImage(doc, box) {
  const lay = doc.hwpLayout;
  const prv = lay && lay.prvImage;
  if (!prv || !doc.prvUrl) {
    box.append(el('p', { class: 'note-line', attrs: { id: 'hwpPrvMissing' }, text: t('hwpPrvMissing') }));
    return;
  }
  const img = el('img', { class: 'hwp-prv-img', attrs: { id: 'hwpPrvImg', alt: t('hwpPrvAlt'), src: doc.prvUrl, draggable: 'false' } });
  img.addEventListener('error', () => { img.replaceWith(el('p', { class: 'note-line', text: t('imageBlocked') })); }, { once: true });
  try { img.draggable = false; } catch (_) { /* noop */ }
  const wrap = el('div', { class: 'hwp-prv-wrap' }, img);
  // v3.5: 사진 길게 누르기·드래그로 선택/저장 메뉴 또는 끌려다니기 방지(이미지 뷰어와 동일) — 확대 상태 팬은 스크롤 그대로
  const blockNative = (e) => { e.preventDefault(); };
  img.addEventListener('dragstart', blockNative);
  wrap.addEventListener('dragstart', blockNative);
  wrap.addEventListener('contextmenu', blockNative);
  wrap.addEventListener('selectstart', blockNative);
  // v3.5: 1쪽 원본 사진도 핀치 중심점 줌(50~300%) — 화면 폭에 맞춘 100% 기준으로 원본 사진을 키우고 줄인다
  const layout = () => {
    if (!wrap.isConnected) return;
    const z = Math.max(PINCH_MIN, doc.ui.zoom || 1);
    const aw = Math.max(120, wrap.clientWidth); // 몰입 모드에서는 padding 0, 일반 뷰어는 좌우 여백 없음
    const naturalW = img.naturalWidth || prv.width || 595;
    const baseW = Math.min(naturalW, aw);
    img.style.maxWidth = 'none';
    img.style.width = `${Math.round(baseW * z)}px`;
    img.style.height = 'auto';
    wrap.classList.toggle('zoomed', z > 1.001);
  };
  doc._prvLayout = layout;
  if (!img.complete) img.addEventListener('load', () => { if (state.doc === doc && doc._prvLayout === layout) layout(); }, { once: true });
  box.append(
    el('div', { class: 'view-head-row page-view-head' },
      badge(t('hwpPrvBadge'), 'info', 'eye'),
      (prv.width && prv.height ? badge(t('hwpPrvSize', { w: prv.width, h: prv.height, mime: prv.mime }), '') : null)
    ),
    wrap,
    el('p', { class: 'note-line foot-note', text: t('hwpPrvNote') })
  );
  layout();
}

function renderHwpView(doc, box) {
  addTextBanners(doc, box);
  const off = doc.office || { blocks: [] };
  const lay = doc.hwpLayout || null;
  const hasPageLayout = !!(lay && lay.available && lay.pages && lay.pages.length);
  // v3.3: A4 페이지 보기에서는 배지 줄을 없애 본문을 더 크게(버전은 상태바에 표시) ·
  //       폴백/간편 보기에서는 기존처럼 버전 배지 유지
  officeMetaRow(doc, box, [
    (!hasPageLayout && off.version ? badge(`HWP ${off.version}`, '') : null),
  ]);
  if (off.previewOnly) box.append(banner(t('officeHwpPreviewOnly'), 'warn'));

  if (doc.ui.hwpTab === 'prvimage') {
    renderHwpPrvImage(doc, box);
    return;
  }
  if (doc.ui.hwpTab === 'simple') {
    renderHwpSimple(doc, box);
    return;
  }
  // Tab 1: A4 페이지 보기
  if (lay && lay.available && lay.pages && lay.pages.length) {
    const pagesEl = buildHwpPages(doc, lay);
    const holder = el('div', { class: 'hwp-page-holder' }, pagesEl);
    const view = el('div', { class: 'hwp-page-view', attrs: { id: 'hwpPageView' } }, holder);
    const s = lay.stats || {};
    // v3.3: 'A4 페이지 보기 · 페이지 요약' 배지 줄 삭제 — 문서 창을 더 크게
    if (s.truncated) box.append(banner(t('hwpPageTruncated', { n: s.pages || 0 }), 'warn'));
    box.append(
      view,
      el('p', { class: 'note-line page-info-note foot-note', attrs: { id: 'hwpPageNote' }, text: t('hwpPageNote') })
    );
    doc._hwpPages = { pagesEl, view, holder };
    return;
  }
  // 페이지 레이아웃 정보가 없는 파일: 간편 읽기 내용을 그대로 보여 주고 정직하게 안내
  box.append(el('p', { class: 'note-line', attrs: { id: 'hwpPageFallbackNote' }, text: t('hwpPageFallbackNote') }));
  renderHwpSimple(doc, box);
}

/* ============================== 상태 표시줄 ============================== */
function updateStatus(doc) {
  const statusEl = doc && doc._statusEl;
  if (!statusEl) return;
  const leftText = t('statusOriginal') + (doc.edited ? ` · ${t('statusEdited')}` : '');
  const left = el('span', { text: leftText });
  const right = el('span');

  if (isTextKind(doc.kind)) {
    const text = currentText(doc);
    const lines = text === '' ? 0 : text.split('\n').length;
    const lineInfo = t('statusLines', { lines, chars: text.length });
    if ((doc.kind === 'csv' || doc.kind === 'tsv') && doc._csvSummary) {
      const s = doc._csvSummary;
      const parts = [t('csvSummary', { rows: s.rows, cols: s.cols })];
      if (doc.ui.search.trim() || doc.ui.sortCol >= 0) parts.push(t('csvShowing', { shown: s.shown, total: s.rows }));
      parts.push(lineInfo);
      right.textContent = parts.join(' · ');
    } else if ((doc.kind === 'srt' || doc.kind === 'vtt') && doc._subSummary) {
      const parts = [t('srtSummary', { n: doc._subSummary.total })];
      if (doc.ui.search.trim()) parts.push(t('csvShowing', { shown: doc._subSummary.shown, total: doc._subSummary.total }));
      parts.push(lineInfo);
      right.textContent = parts.join(' · ');
    } else {
      right.textContent = lineInfo;
    }
  } else if (doc.kind === 'image') {
    const w = doc.image && doc.image.width;
    const h = doc.image && doc.image.height;
    right.textContent = (w && h)
      ? t('statusImage', { w, h, size: formatBytes(doc.size) })
      : t('statusImageNoSize', { size: formatBytes(doc.size) });
  } else if (doc.kind === 'pdf') {
    right.textContent = doc.pdfTotal ? t('pdfPage', { cur: doc.pdfPage || 1, total: doc.pdfTotal }) : '';
  } else if (doc.kind === 'zip') {
    right.textContent = t('zipSummary', { n: doc.zip.entries.length, size: formatBytes(doc.zip.totalUncompressed) });
  } else if (doc.kind === 'docx') {
    const o = doc.office || {};
    right.textContent = t('officeDocxSummary', { p: o.paragraphs || 0, t: o.tables || 0, i: o.images || 0 });
  } else if (doc.kind === 'xlsx') {
    const s = doc._xlsxSummary;
    if (s) {
      const parts = [t('officeXlsxSummary', { n: s.sheets, f: (doc.office && doc.office.formulaCount) || 0 }), `${s.active} · ${s.rows}×${s.cols}`];
      right.textContent = parts.join(' · ');
    }
  } else if (doc.kind === 'pptx') {
    right.textContent = t('officePptxSummary', { n: (doc.office && doc.office.slides && doc.office.slides.length) || 0 });
  } else if (doc.kind === 'hwpx' || doc.kind === 'hwp') {
    const o = doc.office || {};
    right.textContent = t('officeHwpxSummary', { p: o.paragraphs || 0, t: o.tables || 0, i: o.imagesCount || 0 })
      + (doc.kind === 'hwp' && o.version ? ` · HWP ${o.version}` : '');
  } else if (doc.kind === 'json') {
    right.textContent = `${doc._jsonValid === true ? '✔ ' : doc._jsonValid === false ? '✖ ' : ''}${lineInfoSafe(doc)}`;
  }
  statusEl.replaceChildren(left, right);
  if (doc._noteBtn) statusEl.append(doc._noteBtn); // v3.4: 상태바를 다시 그려도 안내 알약 버튼 유지
}

/* ============================== v3.4: 하단 안내문 접기/펼치기 ============================== */
/* 모든 문서 형식(DOCX·HWP·PDF·PPTX·HWPX·MD·XML·YAML 등)의 하단 안내문(.foot-note)은
   기본 상태 = 완전히 접힘(hidden → display:none, 0줄). 하단 상태바 우측의 작은 알약
   [안내 ▾]를 누를 때만 문서 아래·상태바 위에 슬림하게 펼쳐지고, [접기 ▴]를 누르면 다시 접힌다.
   (보안 경고 배지·배너처럼 꼭 봐야 하는 것은 숨기지 않는다 — .foot-note만 접힘) */
function setupDocNote(doc, contentEl, statusEl) {
  const notes = Array.from(contentEl.children).filter((n) => n.classList && n.classList.contains('note-line') && n.classList.contains('foot-note'));
  if (!notes.length) return;
  const btn = el('button', {
    class: 'doc-note-toggle',
    attrs: { type: 'button', id: 'btnDocNote', 'aria-expanded': 'false' },
    on: { click: () => { doc.ui.noteOpen = !doc.ui.noteOpen; applyDocNote(doc); } },
  });
  doc._noteBtn = btn;
  doc._noteNotes = notes;
  applyDocNote(doc);
  statusEl.append(btn);
}

function applyDocNote(doc) {
  const open = !!doc.ui.noteOpen;
  const notes = doc._noteNotes || [];
  notes.forEach((n) => { if (open) n.removeAttribute('hidden'); else n.setAttribute('hidden', ''); });
  const btn = doc._noteBtn;
  if (!btn) return;
  btn.setAttribute('aria-expanded', open ? 'true' : 'false');
  btn.setAttribute('aria-label', open ? t('docNoteHideAria') : t('docNoteShowAria'));
  btn.title = open ? t('docNoteHideAria') : t('docNoteShowAria');
  btn.textContent = open ? t('docNoteHide') : t('docNoteShow');
}

function lineInfoSafe(doc) {
  const text = currentText(doc);
  const lines = text === '' ? 0 : text.split('\n').length;
  return t('statusLines', { lines, chars: text.length });
}

/* ============================== 저장 · 변환 · 인쇄 ============================== */
function downloadFile(filename, blob) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  a.rel = 'noopener';
  a.style.display = 'none';
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => { try { URL.revokeObjectURL(url); } catch (_) { /* noop */ } }, 5000);
}

function sanitizeFilename(name) {
  return String(name || '').replace(/[\\/:*?"<>|\u0000-\u001F]/g, '_').trim().slice(0, 120) || 'file';
}

function checkCueDraftsBeforeSave(doc) {
  const chk = commitCueDrafts(doc);
  if (chk.ok) return true;
  const first = chk.errors[0];
  toast(`${t('srtTimeSaveBlocked')} ${t(first.key, { n: first.i + 1 })}`);
  renderViewer();
  return false;
}

function saveCopy(doc) {
  try {
    if (!checkCueDraftsBeforeSave(doc)) return;
    doc.text = currentText(doc);
    const base = baseNameOf(doc.name);
    const filename = sanitizeFilename(`${base}${t('saveCopySuffix')}.${doc.ext || 'txt'}`);
    const enc = doc.encoding || 'utf-8';
    const useBom = doc.bom === enc;
    const { bytes, unknownCount } = encodeText(doc.text, enc, { bom: useBom });
    downloadFile(filename, new Blob([bytes], { type: mimeForExt(doc.ext) }));
    doc.edited = false;
    let msg = t('toastSaved', { name: filename });
    if (unknownCount > 0) msg += ' · ' + t('unmappableWarn', { n: unknownCount });
    toast(msg);
    updateStatus(doc);
  } catch (e) {
    toast(t('toastSaveFail'));
  }
}

function openSaveOptionsSheet(doc) {
  if (!checkCueDraftsBeforeSave(doc)) return;
  doc.text = currentText(doc);
  const base = baseNameOf(doc.name);
  const defaultName = `${base}${t('saveCopySuffix')}.${doc.ext || 'txt'}`;
  const nameInput = el('input', { class: 'input', attrs: { type: 'text', id: 'saveNameInput', value: defaultName, spellcheck: 'false' } });
  const encSel = el('select', { class: 'select', attrs: { id: 'saveEncSelect' } });
  encSel.append(el('option', { attrs: { value: 'keep' }, text: t('encodingKeep', { enc: t('encFull.' + (doc.encoding || 'utf-8')) }) }));
  encSel.append(el('option', { attrs: { value: 'utf-8' }, text: t('encodingUtf8') }));
  const warnP = el('p', { class: 'banner warn', attrs: { id: 'saveWarn' } });
  warnP.hidden = true;
  const currentEnc = () => (encSel.value === 'utf-8' ? 'utf-8' : (doc.encoding || 'utf-8'));
  const updateWarn = () => {
    const enc = currentEnc();
    const r = encodeText(doc.text, enc, { bom: doc.bom === enc });
    if (r.unknownCount > 0) { warnP.textContent = t('unmappableWarn', { n: r.unknownCount }); warnP.hidden = false; }
    else warnP.hidden = true;
  };
  encSel.addEventListener('change', updateWarn);
  updateWarn();

  const form = el('form', { class: 'stack-form' },
    el('div', { class: 'field' }, el('label', { attrs: { for: 'saveNameInput' }, text: t('fileNameLabel') }), nameInput),
    el('div', { class: 'field' }, el('label', { attrs: { for: 'saveEncSelect' }, text: t('encodingLabel') }), encSel),
    warnP,
    el('div', { class: 'sheet-actions' },
      el('button', { class: 'btn ghost', attrs: { type: 'button', id: 'saveCancel' }, on: { click: () => closeSheet() } }, el('span', { text: t('cancelBtn') })),
      el('button', { class: 'btn primary', attrs: { type: 'submit', id: 'saveConfirm' } }, icon('download', 17), el('span', { text: t('confirmSave') }))
    )
  );
  form.addEventListener('submit', (e) => {
    e.preventDefault();
    try {
      const enc = currentEnc();
      const fname = sanitizeFilename(String(nameInput.value || '').trim() || defaultName);
      if (!/\.[A-Za-z0-9]{1,6}$/.test(fname)) { /* 확장자 없이 저장해도 그대로 사용 */ }
      const { bytes, unknownCount } = encodeText(doc.text, enc, { bom: doc.bom === enc });
      downloadFile(fname, new Blob([bytes], { type: mimeForExt(doc.ext) }));
      doc.encoding = enc;
      doc.encodingAuto = false;
      doc.bom = null;
      doc.edited = false;
      closeSheet();
      let msg = t('toastSaved', { name: fname });
      if (unknownCount > 0) msg += ' · ' + t('unmappableWarn', { n: unknownCount });
      toast(msg);
      renderViewer();
    } catch (err) {
      toast(t('toastSaveFail'));
    }
  });
  openSheet({ title: t('saveDialogTitle'), content: form });
}

function convIcon(id) {
  if (id === 'md-html') return 'globe';
  if (id === 'md-txt' || id === 'html-txt' || id === 'sub-txt' || id === 'txt-utf8') return 'fileText';
  if (id.startsWith('json')) return id === 'json-csv' ? 'table' : 'braces';
  if (id === 'csv-md') return 'hash';
  if (id === 'csv-tsv' || id === 'tsv-csv') return 'swap';
  if (id.startsWith('csv')) return 'braces';
  if (id.startsWith('srt') || id.startsWith('vtt')) return 'caption';
  return 'file';
}

function doConvert(doc, id) {
  try {
    if (!checkCueDraftsBeforeSave(doc)) return;
    doc.text = currentText(doc);
    const label = id === 'json-pretty' ? t('convLabelPretty') : id === 'json-min' ? t('convLabelMin') : '';
    const res = runConversion(id, doc, label);
    if (!res.ok) { toast(t('toastConvertFail', { msg: t(res.messageKey, res.params) })); return; }
    downloadFile(sanitizeFilename(res.filename), new Blob([res.text], { type: res.mime }));
    toast(t('toastConverted', { name: res.filename }));
  } catch (e) {
    toast(t('toastConvertFail', { msg: t('convFail.unknown') }));
  }
}

function menuItem(iconName, title, desc, onClick, id = null) {
  return el('button', {
    class: 'menu-item',
    attrs: { type: 'button', ...(id ? { id } : {}) },
    on: { click: onClick },
  },
    el('span', { class: 'menu-icon' }, icon(iconName, 19)),
    el('span', { class: 'menu-text' }, el('span', { class: 'menu-title', text: title }), el('span', { class: 'menu-desc', text: desc })),
    el('span', { class: 'menu-arrow' }, icon('chevronRight', 17))
  );
}

/* ---------- v3.6.0 → v3.7.0: 더 많은 형식으로 저장 (TXT · CSV · XLSX · PNG · JPEG) — 모든 지원 형식 전수 ---------- */
const EXTRA_EXPORT_LABEL = { txt: 'TXT', csv: 'CSV', xlsx: 'XLSX', png: 'PNG', jpeg: 'JPEG' };
const EXTRA_EXPORT_ICON = { txt: 'fileText', csv: 'table', xlsx: 'sheet', png: 'image', jpeg: 'image' };
const TEXT_KINDS = ['txt', 'log', 'ini', 'cfg', 'md', 'html', 'csv', 'tsv', 'srt', 'vtt', 'json', 'xml', 'yaml'];
const PAGED_KINDS = ['pdf', 'docx', 'hwp', 'pptx'];

/** 지금 문서에서 쓸 수 있는 추가 저장 형식 목록 (v3.7.0: 바로뷰가 여는 모든 형식에 TXT·PNG·JPEG 등 전수 제공) */
function extraExportsFor(doc) {
  const out = [];
  if (!doc) return out;
  const k = doc.kind;
  if (k === 'image') return ['png', 'jpeg'];
  if (k === 'zip' || ['pdf', 'docx', 'hwp', 'hwpx', 'pptx', 'xlsx', ...TEXT_KINDS].includes(k)) out.push('txt');
  if (['csv', 'tsv', 'json', 'xlsx'].includes(k)) out.push('csv');
  if (['csv', 'tsv', 'json', 'xlsx'].includes(k)) out.push('xlsx');
  out.push('png', 'jpeg');
  return out;
}

/** 형식별 설명 문구 키 (문서 종류에 따라 다르게 안내) */
function extraExportDescKey(doc, fmt) {
  const k = doc.kind;
  if (fmt === 'txt') {
    if (k === 'pdf') return 'extra.txt.desc.pdf';
    if (k === 'xlsx') return 'extra.txt.desc.xlsx';
    if (k === 'zip') return 'extra.txt.desc.zip';
    if (['docx', 'hwp', 'hwpx', 'pptx'].includes(k)) return 'extra.txt.desc.office';
    return 'extra.txt.desc.text';
  }
  if (fmt === 'csv') return k === 'xlsx' ? 'extra.csv.desc' : 'extra.csv.desc.convert';
  if (fmt === 'xlsx') return k === 'xlsx' ? 'extra.xlsx.desc.clean' : 'extra.xlsx.desc.convert';
  const group = k === 'image' ? 'image' : k === 'pdf' ? 'pdf' : ['docx', 'hwp', 'hwpx', 'pptx'].includes(k) ? 'office' : k === 'zip' ? 'zip' : 'text';
  return fmt === 'jpeg' ? `extra.jpeg.desc.${group}` : `extra.png.desc.${group}`;
}

/** 내보내기 범위 N쪽을 확정할 수 있는 형식(PDF·PPTX·DOCX 페이지 보기·HWP 페이지 보기)의 쪽 수 — 모르면 0 */
function exportRangeTotal(doc) {
  try {
    const k = doc.kind;
    if (k === 'pdf') return Math.max(0, Number(doc.pdfTotal || (doc.pdfSess && doc.pdfSess.numPages) || 0));
    if (k === 'pptx') return ((doc.office && doc.office.slides) || []).length;
    if (k === 'docx') return (doc.ui.docxTab === 'page' && !doc.ui.docxFallback && doc._docxPage && doc._docxPage.pages) ? doc._docxPage.pages : 0;
    if (k === 'hwp') return (doc.ui.hwpTab === 'page' && doc.hwpLayout && doc.hwpLayout.pages) ? doc.hwpLayout.pages.length : 0;
  } catch (_) { /* noop */ }
  return 0;
}

function buildExtraExportSection(doc) {
  const fmts = extraExportsFor(doc);
  if (!fmts.length) return null;
  // v3.7.0: 범위 선택 UI — 기본값은 반드시 '전체 페이지'(all)
  doc.ui.exportRange = 'all';
  const hasPics = fmts.includes('png') || fmts.includes('jpeg');
  const n = hasPics ? exportRangeTotal(doc) : 0;
  let rangeRow = null;
  if (hasPics) {
    const allBtn = el('button', {
      class: 'seg-btn active',
      attrs: { type: 'button', id: 'rangeAll', 'aria-pressed': 'true', 'data-range': 'all', title: t('rangeAllAria') },
      on: { click: () => setRange('all') },
    }, el('span', { text: n > 1 ? t('rangeAllN', { n }) : t('rangeAll') }));
    const curBtn = el('button', {
      class: 'seg-btn',
      attrs: { type: 'button', id: 'rangeCurrent', 'aria-pressed': 'false', 'data-range': 'current', title: t('rangeCurrentAria') },
      on: { click: () => setRange('current') },
    }, el('span', { text: t('rangeCurrent') }));
    const setRange = (r) => {
      doc.ui.exportRange = r === 'current' ? 'current' : 'all';
      allBtn.classList.toggle('active', doc.ui.exportRange === 'all');
      curBtn.classList.toggle('active', doc.ui.exportRange === 'current');
      allBtn.setAttribute('aria-pressed', doc.ui.exportRange === 'all' ? 'true' : 'false');
      curBtn.setAttribute('aria-pressed', doc.ui.exportRange === 'current' ? 'true' : 'false');
    };
    const seg = el('div', { class: 'seg export-range', attrs: { id: 'exportRange', role: 'group', 'aria-label': t('rangeAria') } }, allBtn, curBtn);
    rangeRow = el('div', { class: 'export-range-row' },
      el('span', { class: 'export-range-label', text: t('rangeLabel') }),
      seg
    );
  }
  const grid = el('div', { class: 'export-grid', attrs: { id: 'exportExtraGrid', role: 'group', 'aria-label': t('sheetExtraTitle') } });
  for (const f of fmts) {
    grid.append(el('button', {
      class: 'export-chip',
      attrs: { type: 'button', id: `export-${f}`, 'data-export': f },
      on: { click: () => { closeSheet(); doExtraExport(doc, f); } },
    },
      el('span', { class: 'export-chip-ico' }, icon(EXTRA_EXPORT_ICON[f] || 'file', 18)),
      el('span', { class: 'export-chip-text' },
        el('span', { class: 'export-chip-name', text: EXTRA_EXPORT_LABEL[f] }),
        el('span', { class: 'export-chip-desc', text: t(extraExportDescKey(doc, f)) })
      )
    ));
  }
  return el('section', { attrs: { id: 'exportExtraSection' } },
    el('h3', { class: 'sheet-section-title', text: t('sheetExtraTitle') }),
    el('p', { class: 'sheet-section-sub', text: t('sheetExtraSub') }),
    rangeRow,
    grid
  );
}

let extraExportBusy = false;
let exportJob = null;

/** v3.7.0: 내보내기 진행률 카드 (진행률 바 + {cur} / {total}쪽… + 취소 버튼) */
function startExportJob() {
  const job = { cancelled: false, opened: false, textEl: null, barEl: null };
  job.open = () => {
    if (job.opened) return;
    job.opened = true;
    const o = $('overlayRoot');
    if (!o) return;
    const txt = el('p', { class: 'export-progress-text', attrs: { id: 'exportProgressText', role: 'status', 'aria-live': 'polite' }, text: t('exportProgressPrep') });
    const bar = el('div', { class: 'export-progress-fill', attrs: { id: 'exportProgressBar' } });
    const track = el('div', { class: 'export-progress-track', attrs: { role: 'progressbar', 'aria-valuemin': '0', 'aria-valuemax': '100', 'aria-valuenow': '0' } }, bar);
    const cancelBtn = el('button', { class: 'btn ghost', attrs: { type: 'button', id: 'exportProgressCancel' }, on: { click: () => job.cancel() } }, el('span', { text: t('cancelBtn') }));
    const card = el('div', { class: 'export-progress-card', attrs: { role: 'dialog', 'aria-modal': 'true', 'aria-label': t('exportProgressTitle') } },
      el('h3', { class: 'export-progress-title', text: t('exportProgressTitle') }),
      txt, track,
      el('div', { class: 'export-progress-actions' }, cancelBtn));
    const backdrop = el('div', { class: 'sheet-backdrop export-progress-backdrop', attrs: { id: 'exportProgress' } }, card);
    o.replaceChildren(backdrop);
    document.body.classList.add('sheet-open');
    job.textEl = txt;
    job.barEl = bar;
    job.cancelBtn = cancelBtn;
  };
  job.cancel = () => {
    job.cancelled = true;
    if (job.textEl) job.textEl.textContent = t('exportProgressCanceling');
    if (job.cancelBtn) job.cancelBtn.disabled = true;
  };
  job.setTotal = (total) => {
    if (total > 1) { job.open(); job.setStep(0, total); }
  };
  job.setStep = (cur, total) => {
    if (total > 1) job.open();
    if (job.textEl) job.textEl.textContent = total > 1 ? t('exportProgressText', { cur, total }) : t('exportProgressSingle');
    if (job.barEl) job.barEl.style.width = `${total > 0 ? Math.max(0, Math.min(100, Math.round((cur / total) * 100))) : 0}%`;
  };
  job.finish = () => {
    if (!job.opened) return;
    try {
      const o = $('overlayRoot');
      if (o && o.querySelector('#exportProgress')) { o.replaceChildren(); document.body.classList.remove('sheet-open'); }
    } catch (_) { /* noop */ }
  };
  return job;
}

/** v3.7.0: PDF 원본 바이트 전체를 새 사본 .pdf로 직접 저장 (window.print 경유 0 — 핵→베지 버그 원천 차단) */
function savePdfCopy(doc) {
  try {
    const bytes = doc.bytes instanceof Uint8Array ? doc.bytes : new Uint8Array(doc.bytes || []);
    if (!bytes.length) { toast(t('toastSaveFail')); return; }
    const base = safeFileBaseName(doc.name || 'document');
    const filename = sanitizeFilename(`${base}${t('saveCopySuffix')}.pdf`);
    downloadFile(filename, new Blob([bytes], { type: 'application/pdf' }));
    const n = doc.pdfTotal || (doc.pdfSess && doc.pdfSess.numPages) || 0;
    toast(t('toastPdfSaved', { name: filename, n }));
  } catch (e) { toast(t('toastSaveFail')); }
}

function xlsxMime() {
  return 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
}
const tick = () => new Promise((res) => setTimeout(res, 0));

async function doExtraExport(doc, fmt) {
  if (extraExportBusy) return;
  extraExportBusy = true;
  let job = null;
  try {
    if (!checkCueDraftsBeforeSave(doc)) return;
    const base = safeFileBaseName(doc.name || 'document');
    let res = null;
    if (fmt === 'txt') res = await exportTxtResult(doc, base);
    else if (fmt === 'csv') res = exportCsvResult(doc, base);
    else if (fmt === 'xlsx') res = exportXlsxResult(doc, base);
    else if (fmt === 'png' || fmt === 'jpeg') {
      const range = doc.ui.exportRange === 'current' ? 'current' : 'all';
      if (range === 'all' && doc.kind !== 'image') {
        job = exportJob = startExportJob();
        res = await exportAllPagesPictureResult(doc, base, fmt, job);
      } else {
        res = await exportPictureResult(doc, base, fmt);
      }
    }
    if (job) { job.finish(); exportJob = null; }
    if (!res) return;
    if (res.cancelled) { toast(t('toastExportCanceled')); return; }
    if (!res.ok) {
      toast(t('toastConvertFail', { msg: t(res.messageKey, res.params || {}) }));
      return;
    }
    downloadFile(sanitizeFilename(res.filename), res.blob);
    toast(t('toastExported', { name: res.filename }));
  } catch (e) {
    if (job) { try { job.finish(); } catch (_) { /* noop */ } exportJob = null; }
    toast(t('toastConvertFail', { msg: t('convFail.unknown') }));
  } finally {
    if (job) { try { job.finish(); } catch (_) { /* noop */ } exportJob = null; }
    extraExportBusy = false;
  }
}

/* ---- TXT: 본문 글자만 추출 (PDF · DOCX · HWP · HWPX · PPTX · XLSX · 모든 텍스트 · ZIP 목록) ---- */
async function extraTxtText(doc) {
  const k = doc.kind;
  if (k === 'pdf') {
    if (!doc.pdfSess || !doc.pdfSess.doc) return { ok: false, messageKey: 'extraFail.pdfNotReady' };
    let r;
    try {
      r = await doc.pdfSess.extractText({ maxPages: EXPORT_LIMITS.PDF_TEXT_MAX_PAGES, maxChars: EXPORT_LIMITS.PDF_TEXT_MAX_CHARS });
    } catch (_) {
      return { ok: false, messageKey: 'extraFail.pdfText' };
    }
    let text = (r && r.text) || '';
    if (!text.trim()) return { ok: false, messageKey: 'extraFail.pdfNoText' };
    if (r.truncated) {
      text += '\n\n' + t('extraTxtTruncNote', { shown: Math.min(r.totalPages || 0, EXPORT_LIMITS.PDF_TEXT_MAX_PAGES), total: r.totalPages || 0 });
    }
    return { ok: true, text };
  }
  if (k === 'docx') {
    const text = htmlToPlainTextBlocks(doc.office && doc.office.html);
    return text.trim() ? { ok: true, text } : { ok: false, messageKey: 'extraFail.noText' };
  }
  if (k === 'hwp' || k === 'hwpx') {
    const text = blocksToText(doc.office && doc.office.blocks);
    return text.trim() ? { ok: true, text } : { ok: false, messageKey: 'extraFail.noText' };
  }
  if (k === 'pptx') {
    const text = pptxToText(doc.office, { slide: t('extraSlideWord'), notes: t('extraNotesWord') });
    return text.trim() ? { ok: true, text } : { ok: false, messageKey: 'extraFail.noText' };
  }
  if (k === 'xlsx') {
    const text = xlsxToText(doc.office);
    return text.trim() ? { ok: true, text } : { ok: false, messageKey: 'extraFail.noText' };
  }
  if (k === 'zip') {
    const entries = ((doc.zip && doc.zip.entries) || []).filter((e) => !e.isDir);
    if (!entries.length) return { ok: false, messageKey: 'extraFail.noText' };
    const lines = entries.map((e) => `${e.name}\t${e.uncompSize}\t${e.compSize}`);
    return { ok: true, text: lines.join('\n') };
  }
  if (k === 'md') {
    const out = mdToPlainText(currentText(doc));
    return out.trim() ? { ok: true, text: out } : { ok: false, messageKey: 'extraFail.noText' };
  }
  if (k === 'html') {
    const out = htmlToPlainText(currentText(doc));
    return out.trim() ? { ok: true, text: out } : { ok: false, messageKey: 'extraFail.noText' };
  }
  if (k === 'srt' || k === 'vtt') {
    if (!doc.subFailed && doc.cues && doc.cues.length) return { ok: true, text: cuesToPlainText(doc.cues) };
    const out = String(currentText(doc) || '').trim();
    return out ? { ok: true, text: out } : { ok: false, messageKey: 'extraFail.noText' };
  }
  if (k === 'csv' || k === 'tsv') {
    const delim = k === 'tsv' ? '\t' : ',';
    const { rows } = parseDelimited(currentText(doc), delim);
    if (!rows.length) return { ok: false, messageKey: 'extraFail.noText' };
    const out = rows.map((r) => (r || []).map((c) => String(c == null ? '' : c).replace(/\s*\n\s*/g, ' ')).join('\t').replace(/[\t ]+$/g, '')).join('\n');
    return out.trim() ? { ok: true, text: out } : { ok: false, messageKey: 'extraFail.noText' };
  }
  if (['txt', 'log', 'ini', 'cfg', 'json', 'xml', 'yaml'].includes(k)) {
    const out = String(currentText(doc) == null ? '' : currentText(doc));
    return out.trim() ? { ok: true, text: out } : { ok: false, messageKey: 'extraFail.noText' };
  }
  return { ok: false, messageKey: 'convFail.unsupported' };
}

async function exportTxtResult(doc, base) {
  const r = await extraTxtText(doc);
  if (!r.ok) return r;
  const text = r.text.endsWith('\n') ? r.text : r.text + '\n';
  return { ok: true, filename: `${base}.txt`, blob: new Blob([text], { type: 'text/plain;charset=utf-8' }) };
}

/* ---- CSV: XLSX 현재 시트 · CSV/TSV/JSON → RFC 4180 · UTF-8 BOM · 수식 주입 방지 ---- */
function exportCsvResult(doc, base) {
  const k = doc.kind;
  if (k === 'csv' || k === 'tsv') {
    const delim = k === 'tsv' ? '\t' : ',';
    const { rows } = parseDelimited(currentText(doc), delim);
    if (!rows.length) return { ok: false, messageKey: 'convFail.empty' };
    return { ok: true, filename: `${base}.csv`, blob: new Blob([sheetRowsToCsvBytes(rows)], { type: 'text/csv;charset=utf-8' }) };
  }
  if (k === 'json') {
    const r = jsonToCsv(currentText(doc));
    if (!r.ok) {
      const key = r.reason === 'invalid-json' ? 'convFail.jsonInvalid' : `convFail.jsonCsv.${r.reason}`;
      return { ok: false, messageKey: key, params: { line: '', column: '' } };
    }
    const rows = delimitedToRows(r.csv, ',');
    if (!rows.length) return { ok: false, messageKey: 'convFail.empty' };
    return { ok: true, filename: `${base}.csv`, blob: new Blob([sheetRowsToCsvBytes(rows)], { type: 'text/csv;charset=utf-8' }) };
  }
  const sheets = (doc.office && doc.office.sheets) || [];
  if (!sheets.length) return { ok: false, messageKey: 'convFail.empty' };
  const idx = Math.min(Math.max(0, doc.ui.activeSheet || 0), sheets.length - 1);
  const sh = sheets[idx];
  if (!sh || !Array.isArray(sh.rows) || !sh.rows.length) return { ok: false, messageKey: 'convFail.empty' };
  const bytes = sheetRowsToCsvBytes(sh.rows);
  const fname = sheets.length > 1 ? `${base}_${safeSheetFilePart(sh.name)}.csv` : `${base}.csv`;
  return { ok: true, filename: fname, blob: new Blob([bytes], { type: 'text/csv;charset=utf-8' }) };
}

/* ---- XLSX: CSV/TSV/JSON → 엑셀 통합문서 · XLSX/XLSM/XLS → 매크로 제거 깨끗한 사본 ---- */
function exportXlsxResult(doc, base) {
  const k = doc.kind;
  if (k === 'xlsx') {
    const bytes = cleanXlsxCopy(doc.bytes);
    return { ok: true, filename: `${base}.xlsx`, blob: new Blob([bytes], { type: xlsxMime() }) };
  }
  let rows = null;
  if (k === 'csv' || k === 'tsv') {
    rows = delimitedToRows(currentText(doc), k === 'tsv' ? '\t' : ',');
    if (!rows.length) return { ok: false, messageKey: 'convFail.empty' };
  } else if (k === 'json') {
    const r = jsonToCsv(currentText(doc));
    if (!r.ok) {
      const key = r.reason === 'invalid-json' ? 'convFail.jsonInvalid' : `convFail.jsonCsv.${r.reason}`;
      return { ok: false, messageKey: key, params: { line: '', column: '' } };
    }
    rows = delimitedToRows(r.csv, ',');
    if (!rows.length) return { ok: false, messageKey: 'convFail.empty' };
  } else {
    return { ok: false, messageKey: 'convFail.unsupported' };
  }
  const bytes = rowsToXlsxBytes(rows, sanitizeSheetName(base));
  return { ok: true, filename: `${base}.xlsx`, blob: new Blob([bytes], { type: xlsxMime() }) };
}

/* ---- PNG / JPEG: 이미지 변환 · PDF 쪽 · 모든 형식 현재 화면/전체 페이지 캡처 (v3.7.0) ---- */
const CAPTURE_EXTRA_CSS = '\n.print-capture-wrap, .print-capture-wrap .office-preview, .print-capture-wrap .docx-preview, .print-capture-wrap .hwp-preview, .print-capture-wrap .hwpx-preview, .print-capture-wrap .pptx-view { max-height: none !important; overflow: visible !important; }\n.print-capture-wrap .table-scroll, .print-capture-wrap .office-table-wrap { overflow: visible !important; max-height: none !important; }\n.print-capture-wrap .cue-list, .print-capture-wrap .text-view, .print-capture-wrap .code-view, .print-capture-wrap .md-preview { max-height: none !important; overflow: visible !important; }\n';

async function captureTextCurrentView(doc, fmt, imageMap) {
  const kind = doc.kind;
  if (doc.ui.mode !== 'edit') {
    let sel = '';
    if (kind === 'txt' || kind === 'log' || kind === 'ini' || kind === 'cfg') sel = '#content .text-view';
    else if (kind === 'md') sel = '#content .md-preview';
    else if (kind === 'csv' || kind === 'tsv') sel = '#content .table-scroll';
    else if (kind === 'srt' || kind === 'vtt') sel = '#content .cue-list, #content .text-view';
    else if (kind === 'json' || kind === 'xml' || kind === 'yaml') sel = '#content .code-view';
    else if (kind === 'html') sel = doc.ui.htmlTab === 'preview' ? '' : '#content .code-view';
    if (sel) {
      const elx = document.querySelector(sel);
      if (elx) return await captureElementToBlob(elx, { format: fmt, imageMap, extraCss: CAPTURE_EXTRA_CSS });
    }
  }
  const root = buildFlowRoot(doc);
  if (!root) return null;
  const r = await captureElementSlices(root, { format: fmt, width: EXPORT_LIMITS.FLOW_CAPTURE_WIDTH, singlePage: true, imageMap });
  if (r && r.ok && r.blobs.length) return { blob: r.blobs[0].blob };
  return null;
}

async function captureDocView(doc, fmt) {
  const kind = doc.kind;
  const imageMap = buildImageDataUrlMap(doc.office);
  if (kind === 'docx') {
    if (doc.ui.docxTab === 'page' && !doc.ui.docxFallback && doc._docxPage && doc._docxPage.bodyHost && doc._docxPage.bodyHost.isConnected) {
      const wrapper = doc._docxPage.bodyHost.querySelector('.docx-wrapper');
      const nat = doc._docxNatural;
      if (wrapper && nat && nat.w && nat.h) {
        return await captureElementToBlob(wrapper, {
          format: fmt, width: nat.w, height: nat.h, imageMap,
          extraCss: CAPTURE_EXTRA_CSS + '.docx-wrapper { background: #FFFFFF !important; padding: 0 !important; display: block !important; } .docx-wrapper > section.docx { box-shadow: none !important; margin: 0 auto 12px !important; } .docx-wrapper > section.docx:last-child { margin-bottom: 0 !important; }',
        });
      }
    }
    const simple = document.querySelector('#viewViewer .docx-preview');
    if (simple) return await captureElementToBlob(simple, { format: fmt, imageMap, extraCss: CAPTURE_EXTRA_CSS });
    return null;
  }
  if (kind === 'hwp') {
    if (doc.ui.hwpTab === 'prvimage') {
      if (!doc.prvUrl) return null;
      try {
        const prvDoc = { image: { url: doc.prvUrl, width: doc.hwpLayout && doc.hwpLayout.prvImage ? doc.hwpLayout.prvImage.width : 0, height: doc.hwpLayout && doc.hwpLayout.prvImage ? doc.hwpLayout.prvImage.height : 0 } };
        const r = await imageDocToBlob(prvDoc, fmt);
        return r && r.blob ? { blob: r.blob } : null;
      } catch (_) { return null; }
    }
    if (doc.ui.hwpTab === 'page' && doc._hwpPages && doc._hwpPages.pagesEl && doc._hwpPages.pagesEl.isConnected) {
      const pagesEl = doc._hwpPages.pagesEl;
      const first = pagesEl.firstElementChild;
      const w = Math.max(1, Math.ceil((first && first.offsetWidth) || pagesEl.scrollWidth || 1));
      const h = Math.max(1, Math.ceil(pagesEl.scrollHeight || 1));
      return await captureElementToBlob(pagesEl, {
        format: fmt, width: w, height: h, clearTransform: true, imageMap,
        extraCss: CAPTURE_EXTRA_CSS + '.hwp-page { box-shadow: none !important; } .hwp-pages { align-items: flex-start !important; }',
      });
    }
    const simple = document.querySelector('#viewViewer .hwp-preview');
    if (simple) return await captureElementToBlob(simple, { format: fmt, imageMap, extraCss: CAPTURE_EXTRA_CSS });
    return null;
  }
  if (kind === 'hwpx') {
    const elx = document.querySelector('#viewViewer .hwpx-preview');
    if (elx) return await captureElementToBlob(elx, { format: fmt, imageMap, extraCss: CAPTURE_EXTRA_CSS });
    return null;
  }
  if (kind === 'pptx') {
    const elx = document.querySelector('#viewViewer .pptx-view');
    if (elx) return await captureElementToBlob(elx, { format: fmt, imageMap, extraCss: CAPTURE_EXTRA_CSS });
    return null;
  }
  if (kind === 'xlsx') {
    const elx = document.querySelector('#content .office-table-wrap, #content .table-scroll');
    if (elx) return await captureElementToBlob(elx, { format: fmt, imageMap, extraCss: CAPTURE_EXTRA_CSS });
    return await captureTextCurrentView(doc, fmt, imageMap);
  }
  if (kind === 'zip') {
    const elx = document.querySelector('#content .zip-table-wrap, #content .zip-preview-wrap, #content .zip-preview-img-wrap');
    if (elx) return await captureElementToBlob(elx, { format: fmt, extraCss: CAPTURE_EXTRA_CSS });
    return await captureTextCurrentView(doc, fmt, imageMap);
  }
  if (TEXT_KINDS.includes(kind)) return await captureTextCurrentView(doc, fmt, imageMap);
  return null;
}

async function exportPictureResult(doc, base, fmt) {
  const k = doc.kind;
  const ext = fmt === 'jpeg' ? 'jpg' : 'png';
  if (k === 'image') {
    try {
      const r = await imageDocToBlob(doc, fmt);
      return { ok: true, filename: `${base}.${ext}`, blob: r.blob };
    } catch (e) {
      const msg = String((e && e.message) || '');
      return { ok: false, messageKey: msg === 'img-decode-fail' ? 'imgDecodeFail' : 'extraFail.canvas' };
    }
  }
  if (k === 'pdf') {
    if (!doc.pdfSess || !doc.pdfSess.doc) return { ok: false, messageKey: 'extraFail.pdfNotReady' };
    try {
      const canvas = await doc.pdfSess.renderPageForImage(doc.pdfPage || 1, 2, EXPORT_LIMITS.PDF_IMAGE_MAX_PIXELS);
      if (!canvas) return { ok: false, messageKey: 'extraFail.canvas' };
      const r = await canvasElementToBlob(canvas, fmt);
      const page = Math.max(1, doc.pdfPage || 1);
      return { ok: true, filename: `${base}_p${page}.${ext}`, blob: r.blob };
    } catch (_) {
      return { ok: false, messageKey: 'extraFail.canvas' };
    }
  }
  const cap = await captureDocView(doc, fmt);
  if (!cap || !cap.blob) return { ok: false, messageKey: 'extraFail.capture' };
  return { ok: true, filename: `${base}.${ext}`, blob: cap.blob };
}

/* ---- v3.7.0: 전체 페이지 PNG/JPEG — PDF 쪽마다 · DOCX/HWP 페이지마다 · PPTX 슬라이드마다 · 흐름 문서는 A4 높이로 분할 ---- */
function buildSlidePrintableNode(doc, s) {
  const sec = el('section', { class: 'print-slide' },
    el('h3', { class: 'print-note', text: `${t('slideLabel', { n: s.num })}${s.title ? ' — ' + s.title : ''}` }));
  for (const p of s.paragraphs || []) sec.append(el('p', { class: 'print-md office-print-p', text: (p.bullet ? '• ' : '') + p.text }));
  for (const rows of s.tables || []) sec.append(buildPrintTable(rows));
  for (const ref of s.images || []) {
    const im = findOfficeImage(doc, ref.key);
    if (im) { const img = el('img', { class: 'print-img', attrs: { alt: im.alt || '' } }); img.src = im.url; sec.append(img); }
  }
  if (s.notes) sec.append(el('p', { class: 'print-note', text: `${t('slideNotes')}: ${s.notes}` }));
  return sec;
}

async function allPagesPictureBlobs(doc, fmt, job) {
  const k = doc.kind;
  const imageMap = buildImageDataUrlMap(doc.office);
  const isCancel = () => !!(job && job.cancelled);
  const step = (cur, total) => { if (job) job.setStep(cur, total); };
  if (k === 'pdf') {
    if (!doc.pdfSess || !doc.pdfSess.doc) return { ok: false, messageKey: 'extraFail.pdfNotReady' };
    const totalAll = doc.pdfTotal || doc.pdfSess.numPages || 0;
    if (!totalAll) return { ok: false, messageKey: 'extraFail.pdfNotReady' };
    const total = Math.min(totalAll, EXPORT_LIMITS.PDF_IMAGE_MAX_PAGES);
    if (job) job.setTotal(total);
    const blobs = [];
    for (let i = 1; i <= total; i++) {
      if (isCancel()) return { ok: false, cancelled: true };
      step(i, total);
      const canvas = await doc.pdfSess.renderPageForImage(i, 2, EXPORT_LIMITS.PDF_IMAGE_MAX_PIXELS);
      if (!canvas) return { ok: false, messageKey: 'extraFail.canvas' };
      if (isCancel()) { canvas.width = 0; canvas.height = 0; return { ok: false, cancelled: true }; }
      const r = await canvasElementToBlob(canvas, fmt);
      blobs.push({ blob: r.blob });
      await tick();
    }
    if (!blobs.length) return { ok: false, messageKey: 'extraFail.canvas' };
    return { ok: true, blobs, total: blobs.length, totalAll, paged: true };
  }
  if (k === 'docx' && doc.ui.docxTab === 'page' && !doc.ui.docxFallback && doc._docxPage && doc._docxPage.bodyHost) {
    const sections = Array.from(doc._docxPage.bodyHost.querySelectorAll('.docx-wrapper > section.docx'));
    if (sections.length) {
      const total = sections.length;
      if (job) job.setTotal(total);
      const extra = CAPTURE_EXTRA_CSS + '\n.docx-wrapper { background: #FFFFFF !important; padding: 0 !important; display: block !important; }\n.docx-wrapper > section.docx { box-shadow: none !important; margin: 0 !important; border: none !important; }';
      const blobs = [];
      for (let i = 0; i < total; i++) {
        if (isCancel()) return { ok: false, cancelled: true };
        step(i + 1, total);
        const sec = sections[i];
        const w = Math.max(1, Math.ceil(sec.offsetWidth || 794));
        const h = Math.max(1, Math.ceil(sec.offsetHeight || 1123));
        const wrapEl = document.createElement('div');
        wrapEl.className = 'docx-wrapper';
        wrapEl.append(sec.cloneNode(true));
        const cap = await captureElementToBlob(wrapEl, { format: fmt, width: w, height: h, imageMap, extraCss: extra });
        if (!cap || !cap.blob) return { ok: false, messageKey: 'extraFail.capture' };
        blobs.push({ blob: cap.blob });
        await tick();
      }
      return { ok: true, blobs, total, paged: true };
    }
  }
  if (k === 'hwp' && doc.ui.hwpTab === 'page' && doc._hwpPages && doc._hwpPages.pagesEl && doc._hwpPages.pagesEl.isConnected) {
    const pages = Array.from(doc._hwpPages.pagesEl.querySelectorAll('.hwp-page'));
    if (pages.length) {
      const total = pages.length;
      if (job) job.setTotal(total);
      const extra = CAPTURE_EXTRA_CSS + '\n.hwp-page { box-shadow: none !important; border: none !important; margin: 0 !important; }';
      const blobs = [];
      for (let i = 0; i < total; i++) {
        if (isCancel()) return { ok: false, cancelled: true };
        step(i + 1, total);
        const pgEl = pages[i];
        const w = Math.max(1, Math.ceil(pgEl.offsetWidth || 794));
        const h = Math.max(1, Math.ceil(pgEl.offsetHeight || 1123));
        const cap = await captureElementToBlob(pgEl, { format: fmt, width: w, height: h, imageMap, extraCss: extra });
        if (!cap || !cap.blob) return { ok: false, messageKey: 'extraFail.capture' };
        blobs.push({ blob: cap.blob });
        await tick();
      }
      return { ok: true, blobs, total, paged: true };
    }
  }
  if (k === 'pptx') {
    const slides = (doc.office && doc.office.slides) || [];
    if (!slides.length) return { ok: false, messageKey: 'extraFail.emptyDoc' };
    const total = slides.length;
    if (job) job.setTotal(total);
    const blobs = [];
    for (let i = 0; i < total; i++) {
      if (isCancel()) return { ok: false, cancelled: true };
      step(i + 1, total);
      const node = buildSlidePrintableNode(doc, slides[i]);
      const r = await captureElementSlices(node, { format: fmt, width: EXPORT_LIMITS.FLOW_CAPTURE_WIDTH, singlePage: true, imageMap });
      if (!r || !r.ok || !r.blobs.length) return { ok: false, messageKey: 'extraFail.capture' };
      blobs.push({ blob: r.blobs[0].blob });
      await tick();
    }
    return { ok: true, blobs, total, paged: true };
  }
  // 흐름 문서(텍스트 전 형식 · HWPX · HWP 간편/원본사진 · DOCX 간편 · XLSX 전체 시트 · ZIP 목록)
  const root = buildFlowRoot(doc);
  if (!root) return { ok: false, messageKey: 'extraFail.emptyDoc' };
  const r = await captureElementSlices(root, {
    format: fmt,
    width: EXPORT_LIMITS.FLOW_CAPTURE_WIDTH,
    sliceHeightCss: EXPORT_LIMITS.FLOW_SLICE_CSS_HEIGHT,
    imageMap,
    onTotal: (total) => { if (job && total > 1) job.setTotal(total); },
    onSlice: (cur, total) => step(cur, total),
    isCancelled: isCancel,
  });
  if (r.cancelled) return { ok: false, cancelled: true };
  if (!r.ok || !r.blobs.length) return { ok: false, messageKey: 'extraFail.capture' };
  return { ok: true, blobs: r.blobs, total: r.blobs.length, paged: false };
}

async function exportAllPagesPictureResult(doc, base, fmt, job) {
  const k = doc.kind;
  const ext = fmt === 'jpeg' ? 'jpg' : 'png';
  if (k === 'image') {
    try {
      const r = await imageDocToBlob(doc, fmt);
      return { ok: true, filename: `${base}.${ext}`, blob: r.blob };
    } catch (e) {
      const msg = String((e && e.message) || '');
      return { ok: false, messageKey: msg === 'img-decode-fail' ? 'imgDecodeFail' : 'extraFail.canvas' };
    }
  }
  let r = null;
  if (k === 'hwp' && doc.ui.hwpTab === 'prvimage' && doc.prvUrl) {
    try {
      const prvDoc = { image: { url: doc.prvUrl, width: doc.hwpLayout && doc.hwpLayout.prvImage ? doc.hwpLayout.prvImage.width : 0, height: doc.hwpLayout && doc.hwpLayout.prvImage ? doc.hwpLayout.prvImage.height : 0 } };
      const im = await imageDocToBlob(prvDoc, fmt);
      if (im && im.blob) r = { ok: true, blobs: [{ blob: im.blob }], total: 1, paged: false };
    } catch (_) { r = null; }
    if (!r) return { ok: false, messageKey: 'extraFail.canvas' };
  } else {
    r = await allPagesPictureBlobs(doc, fmt, job);
  }
  if (!r.ok) return r;
  const blobs = r.blobs;
  if (blobs.length === 1) {
    const fname = r.paged ? `${base}_p1.${ext}` : `${base}.${ext}`;
    return { ok: true, filename: fname, blob: blobs[0].blob };
  }
  const files = {};
  for (let i = 0; i < blobs.length; i++) {
    files[`${base}_p${String(i + 1).padStart(2, '0')}.${ext}`] = new Uint8Array(await blobs[i].blob.arrayBuffer());
  }
  const zipped = zipSync(files, { level: 0 });
  const zipBlob = new Blob([zipped], { type: 'application/zip' });
  const zipName = `${base}_전체${blobs.length}쪽_${ext}.zip`;
  return { ok: true, filename: zipName, blob: zipBlob, pages: blobs.length };
}

function openExportSheet(doc) {
  const editable = isTextKind(doc.kind);
  const body = el('div');

  // v3.7.0: PDF 문서는 인쇄(window.print)를 타지 않고 원본 바이트를 그대로 사본 .pdf로 직접 저장
  if (doc.kind === 'pdf') {
    const n = exportRangeTotal(doc);
    body.append(el('section', { attrs: { id: 'pdfSaveSection' } },
      el('h3', { class: 'sheet-section-title', text: t('sheetPdfTitle') }),
      el('p', { class: 'sheet-section-sub', text: t('sheetPdfSubNote') }),
      el('div', { class: 'menu' },
        menuItem('download', t('savePdfItem'), n > 0 ? t('savePdfSub', { n }) : t('savePdfSubNoN'), () => { closeSheet(); savePdfCopy(doc); }, 'menuSavePdf')
      )
    ));
  }

  if (editable) {
    body.append(el('section', {},
      el('h3', { class: 'sheet-section-title', text: t('sheetSaveTitle') }),
      el('p', { class: 'sheet-section-sub', text: t('sheetSaveSub') }),
      el('div', { class: 'menu' },
        menuItem('download', t('saveCurrentItem'), t('saveCurrentSub', { enc: t('encFull.' + (doc.encoding || 'utf-8')) }), () => { closeSheet(); saveCopy(doc); }, 'menuSaveCurrent'),
        menuItem('pen', t('saveAsItem'), t('saveAsSub'), () => { openSaveOptionsSheet(doc); }, 'menuSaveAs')
      )
    ));
  }

  const conv = editable ? conversionsFor(doc.kind) : [];
  if (conv.length) {
    const items = conv.map((id) => menuItem(convIcon(id), t(`conv.${id}`), t(`conv.${id}.desc`), () => { closeSheet(); doConvert(doc, id); }, `menuConv-${id}`));
    body.append(el('section', {},
      el('h3', { class: 'sheet-section-title', text: t('sheetConvertTitle') }),
      el('p', { class: 'sheet-section-sub', text: t('sheetConvertSub') }),
      el('div', { class: 'menu' }, items)
    ));
  } else if (!editable) {
    body.append(el('p', { class: 'note-line', text: t('sheetViewOnly') }));
  }

  const extra = buildExtraExportSection(doc);
  if (extra) body.append(extra);

  const printItems = [menuItem('printer', doc.kind === 'pdf' ? t('printItemPdf') : t('printItem'), doc.kind === 'pdf' ? t('printSubPdf') : t('printSub'), () => { closeSheet(); doPrint(doc); }, 'menuPrint')];
  if (doc.kind === 'pdf') {
    printItems.push(menuItem('printer', t('printAllItem'), t('printAllSub'), () => { closeSheet(); doPrintAll(doc); }, 'menuPrintAll'));
  }
  body.append(el('section', {},
    el('h3', { class: 'sheet-section-title', text: t('sheetPrintTitle') }),
    el('div', { class: 'menu' }, printItems)
  ));

  openSheet({ title: t('exportBtn'), content: body });
}

/* ---------- 인쇄 ---------- */
function buildPrintTable(rows) {
  const table = el('table', { class: 'print-table' });
  rows.forEach((r, ri) => {
    const tr = el('tr');
    for (const c of r) {
      if (ri === 0) tr.append(el('th', { text: String(c == null ? '' : c) }));
      else tr.append(el('td', { text: String(c == null ? '' : c) }));
    }
    table.append(tr);
  });
  return table;
}

function preparePrint(doc) {
  const root = document.getElementById('printRoot');
  if (!root) return false;
  root.replaceChildren();
  return buildPrintBody(doc, root);
}

/** 문서 내용을 인쇄용 본문(print-* 스타일)으로 채운다 — preparePrint 와 전체 페이지 이미지 캡처(buildFlowRoot) 공용 */
function buildPrintBody(doc, root) {
  doc.text = currentText(doc);

  if (isTextKind(doc.kind)) {
    switch (doc.kind) {
      case 'md': {
        const d = document.createElement('div');
        d.className = 'print-md md-preview';
        d.innerHTML = renderMarkdown(doc.text);
        attachLinkHandler(d);
        root.append(d);
        break;
      }
      case 'csv': case 'tsv': {
        const delim = doc.kind === 'tsv' ? '\t' : ',';
        const { rows } = parseDelimited(doc.text, delim);
        if (rows.length) root.append(buildPrintTable(padRows(rows)));
        break;
      }
      case 'srt': case 'vtt': {
        if (!doc.subFailed && doc.cues) {
          const sep = doc.kind === 'vtt' ? '.' : ',';
          const wrap = el('div');
          for (const c of doc.cues) {
            wrap.append(el('div', { class: 'print-cue' },
              el('div', { class: 'print-cue-time', text: `${formatTimestamp(c.start, sep)} → ${formatTimestamp(c.end, sep)}` }),
              el('div', { class: 'print-cue-text', text: stripCueTags(c.text) })
            ));
          }
          root.append(wrap);
        } else {
          root.append(el('pre', { class: 'print-pre', text: doc.text }));
        }
        break;
      }
      case 'json': {
        const r = formatJson(doc.text);
        root.append(el('pre', { class: 'print-pre', text: r.ok ? r.text : doc.text }));
        break;
      }
      case 'xml': {
        const p = parseXml(doc.text);
        root.append(el('pre', { class: 'print-pre', text: p.ok ? prettyXml(p.doc) : doc.text }));
        break;
      }
      case 'html': {
        const d = document.createElement('div');
        d.className = 'print-md md-preview';
        d.innerHTML = sanitizeHtmlFragment(doc.text);
        root.append(d);
        break;
      }
      default:
        root.append(el('pre', { class: 'print-pre', text: doc.text }));
    }
  } else if (doc.kind === 'image') {
    const img = el('img', { class: 'print-img', attrs: { alt: doc.name } });
    img.src = doc.image.url;
    root.append(img);
  } else if (doc.kind === 'pdf') {
    const dataUrl = doc.pdfSess ? doc.pdfSess.getPrintImage() : null;
    if (!dataUrl) return false;
    const img = el('img', { class: 'print-img', attrs: { alt: doc.name } });
    img.src = dataUrl;
    root.append(img);
  } else if (doc.kind === 'zip') {
    const rows = [[t('zipColName'), t('zipColSize'), t('zipColCompressed'), t('zipColRatio'), t('zipColDate')]];
    for (const e of doc.zip.entries) {
      const ratio = zipRatio(e);
      rows.push([
        e.name,
        e.isDir ? '—' : formatBytes(e.uncompSize),
        e.isDir ? '—' : formatBytes(e.compSize),
        e.isDir ? '—' : (isFinite(ratio) ? `${ratio.toFixed(1)}:1` : '∞'),
        e.date ? formatDosDate(e.date) : '—',
      ]);
    }
    root.append(buildPrintTable(rows));
  } else if (doc.kind === 'docx') {
    const p = doc._docxPage;
    if (doc.ui.docxTab === 'page' && p && p.bodyHost && p.styleHost) {
      // Phase 3: A4 페이지 보기로 인쇄 (정화된 CSS + 정화된 DOM, 안쪽 그림은 data: URL)
      const wrap = el('div', { class: 'print-docx-pageview' });
      const st = document.createElement('style');
      st.textContent = p.styleHost.textContent || '';
      const src = p.bodyHost.querySelector('.docx-wrapper');
      if (src) wrap.append(st, src.cloneNode(true));
      root.append(wrap);
    } else {
      const d = document.createElement('div');
      d.className = 'print-md md-preview';
      d.innerHTML = (doc.office && doc.office.html) || ''; // DOMPurify 정화 HTML
      root.append(d);
    }
  } else if (doc.kind === 'xlsx') {
    const sheets = (doc.office && doc.office.sheets) || [];
    for (const sh of sheets) {
      if (!sh.rows || !sh.rows.length) continue;
      if (sheets.length > 1) root.append(el('h3', { class: 'print-note', text: sh.name }));
      root.append(buildPrintTable(sh.rows));
    }
  } else if (doc.kind === 'pptx') {
    const slides = (doc.office && doc.office.slides) || [];
    for (const s of slides) {
      const sec = el('section', { class: 'print-slide' },
        el('h3', { class: 'print-note', text: `${t('slideLabel', { n: s.num })}${s.title ? ' — ' + s.title : ''}` }));
      for (const p of s.paragraphs || []) sec.append(el('p', { class: 'print-md', text: (p.bullet ? '• ' : '') + p.text }));
      for (const rows of s.tables || []) sec.append(buildPrintTable(rows));
      for (const ref of s.images || []) {
        const im = findOfficeImage(doc, ref.key);
        if (im) { const img = el('img', { class: 'print-img', attrs: { alt: im.alt || '' } }); img.src = im.url; sec.append(img); }
      }
      if (s.notes) sec.append(el('p', { class: 'print-note', text: `${t('slideNotes')}: ${s.notes}` }));
      root.append(sec);
    }
  } else if (doc.kind === 'hwp') {
    const lay = doc.hwpLayout;
    if (doc.ui.hwpTab === 'page' && lay && lay.available && lay.pages && lay.pages.length) {
      // Phase 3: A4 페이지 보기로 인쇄 (화면 상태와 무관하게 새로 조립)
      root.append(el('div', { class: 'print-hwp-pages' }, buildHwpPages(doc, lay)));
    } else if (doc.ui.hwpTab === 'prvimage' && doc.prvUrl) {
      const img = el('img', { class: 'print-img', attrs: { alt: t('hwpPrvAlt'), src: doc.prvUrl } });
      root.append(img);
    } else {
      appendOfficePrintBlocks(doc, root, (doc.office && doc.office.blocks) || []);
    }
  } else if (doc.kind === 'hwpx') {
    appendOfficePrintBlocks(doc, root, (doc.office && doc.office.blocks) || []);
  }
  return root.childNodes.length > 0;
}

function appendOfficePrintBlocks(doc, root, blocks) {
  for (const b of blocks) {
    if (b.type === 'p') root.append(el('p', { class: 'print-md office-print-p', text: b.text }));
    else if (b.type === 'table') root.append(buildPrintTable(b.rows));
    else if (b.type === 'image') {
      const im = findOfficeImage(doc, b.imageKey);
      if (im) { const img = el('img', { class: 'print-img', attrs: { alt: im.alt || '' } }); img.src = im.url; root.append(img); }
    }
  }
}

/** v3.7.0: 전체 페이지 PNG/JPEG용 흐름 문서 루트 — 인쇄용 본문을 그대로 조판해 A4 높이로 분할한다 */
function buildFlowRoot(doc) {
  const wrap = el('div', { class: 'export-flow-doc' });
  const ok = buildPrintBody(doc, wrap);
  return ok ? wrap : null;
}

/** 인쇄 전에 모든 그림(img)의 디코딩을 기다린다 — Android WebView 인쇄 어댑터가 미디코딩 img를 빈 칸으로 찍는 버그 방지 */
function waitImagesDecoded(root) {
  if (!root) return Promise.resolve();
  const imgs = Array.from(root.querySelectorAll('img'));
  return Promise.all(imgs.map((im) => new Promise((res) => {
    let done = false;
    const fin = () => { if (!done) { done = true; res(); } };
    if (im.complete && im.naturalWidth > 0) { fin(); return; }
    im.addEventListener('load', fin, { once: true });
    im.addEventListener('error', fin, { once: true });
    try { if (typeof im.decode === 'function') im.decode().then(fin, fin); } catch (_) { /* noop */ }
    setTimeout(fin, 1500);
  })));
}

async function preparePrintAll(doc) {
  const root = document.getElementById('printRoot');
  if (!root) return false;
  root.replaceChildren();
  if (doc.kind !== 'pdf') return preparePrint(doc);
  if (!doc.pdfSess) return false;
  const total = doc.pdfTotal || doc.pdfSess.numPages || 0;
  if (!total) return false;
  const maxPages = 30; // 인쇄 렌더 안전 한도 (초과 시 정직하게 안내)
  const shown = Math.min(total, maxPages);
  for (let i = 1; i <= shown; i++) {
    const url = await doc.pdfSess.renderPageForPrint(i, 1100);
    if (!url) continue;
    const img = el('img', { class: 'print-img print-pdf-page', attrs: { alt: t('pdfPage', { cur: i, total }) } });
    img.src = url;
    root.append(el('div', { class: 'print-pdf-page-wrap' }, img));
  }
  if (total > shown) root.append(el('p', { class: 'print-note', text: t('pdfPrintLimitNote', { total, shown }) }));
  return root.childNodes.length > 0;
}

async function doPrintAll(doc) {
  try {
    toast(t('pdfPrintPreparing'));
    const ok = await preparePrintAll(doc);
    if (!ok) { toast(t('printUnavailable')); return; }
    await waitImagesDecoded(document.getElementById('printRoot'));
    window.print();
  } catch (e) {
    const root = document.getElementById('printRoot');
    if (root) root.replaceChildren();
    toast(t('printPreparing'));
  }
}

async function doPrint(doc) {
  try {
    if (!preparePrint(doc)) { toast(t('printUnavailable')); return; }
    await waitImagesDecoded(document.getElementById('printRoot'));
    window.print();
  } catch (e) {
    const root = document.getElementById('printRoot');
    if (root) root.replaceChildren();
    toast(t('printPreparing'));
  }
}

/* ============================== 시트 / 정보 ============================== */
function closeSheet() {
  const o = $('overlayRoot');
  if (o) o.replaceChildren();
  document.body.classList.remove('sheet-open');
}

function openSheet({ title, content, wide = false }) {
  const o = $('overlayRoot');
  const backdrop = el('div', { class: 'sheet-backdrop' });
  const sheet = el('div', { class: `sheet${wide ? ' wide' : ''}`, attrs: { role: 'dialog', 'aria-modal': 'true', 'aria-label': title, tabindex: '-1' } });
  const head = el('div', { class: 'sheet-head' },
    el('div', { class: 'sheet-titles' }, el('h2', { class: 'sheet-title', text: title })),
    el('button', { class: 'icon-btn sheet-close', attrs: { type: 'button', id: 'sheetClose', 'aria-label': t('closeBtn') }, on: { click: closeSheet } }, icon('x', 18))
  );
  const body = el('div', { class: 'sheet-body' }, content);
  sheet.append(head, body);
  backdrop.append(sheet);
  backdrop.addEventListener('click', (e) => { if (e.target === backdrop) closeSheet(); });
  o.replaceChildren(backdrop);
  document.body.classList.add('sheet-open');
  requestAnimationFrame(() => { const c = sheet.querySelector('.sheet-close'); if (c) c.focus(); });
  return { sheet, body };
}

function openInfoSheet() {
  const body = el('div');
  const about = el('div', { class: 'info-about' });
  const mascot = $('heroMascot');
  if (mascot) {
    const clone = mascot.cloneNode(true);
    clone.removeAttribute('id');
    clone.removeAttribute('style');
    clone.setAttribute('class', 'info-mascot');
    about.append(clone);
  }
  about.append(el('p', { text: t('aboutVersion') }), el('p', { text: t('brandNote') }));
  // v3.7.0 A안: 정보(ⓘ) 모달에 모모앤굿 미니 토끼(투명 PNG · 오프라인 내장) + 작은 브랜드 표시
  about.append(el('div', { class: 'info-brand', attrs: { id: 'infoBrand' } },
    el('img', { class: 'info-rabbit', attrs: { src: 'icons/momo-rabbit-mini.png', alt: '', width: '34', height: '34' } }),
    el('span', { attrs: { id: 'infoBrandText' }, text: t('madeBy') })
  ));
  body.append(about);

  const infoSection = (title, items, codes = false) => el('section', { class: 'info-section' },
    el('h3', { text: title }),
    el('ul', { class: `info-list${codes ? ' codes' : ''}` }, ...items.map((s) => el('li', { text: s })))
  );

  body.append(infoSection(t('secPrivacy'), [t('privacy1'), t('privacy2'), t('privacy3'), t('privacy4'), t('privacy5'), t('privacy6')]));
  body.append(infoSection(t('secLimits'), [t('limit1'), t('limit2'), t('limit3'), t('limit4'), t('limit5'), t('limit6')]));
  body.append(infoSection(t('secCodes'), ['code.101', 'code.102', 'code.103', 'code.104', 'code.105', 'code.106', 'code.107'].map((k) => t(k)), true));

  const licSec = el('section', { class: 'info-section' });
  licSec.append(el('h3', { text: t('secLicenses') }), el('p', { class: 'note-line', text: t('licIntro') }));
  for (const l of LICENSES) {
    licSec.append(el('div', { class: 'lic-item' },
      el('div', { class: 'lic-name', text: `${l.name} ${l.version}` }),
      el('div', { class: 'lic-meta', text: `${l.license} · ${l.copyright}` }),
      el('details', { class: 'lic-details' },
        el('summary', { text: t('licShow') }),
        el('pre', { class: 'lic-text', text: l.text })
      )
    ));
  }
  for (const c of THIRD_PARTY_COMPONENTS) {
    licSec.append(el('div', { class: 'lic-item' },
      el('div', { class: 'lic-name', text: c.name }),
      el('div', { class: 'lic-meta', text: `${c.license} · ${c.path}` }),
      el('details', { class: 'lic-details' },
        el('summary', { text: t('licShow') }),
        el('pre', { class: 'lic-text', text: c.text })
      )
    ));
  }
  licSec.append(el('p', { class: 'lic-note', text: t('licDualNote') }), el('p', { class: 'lic-note', text: t('licJszipNote') }), el('p', { class: 'lic-note', text: t('licPdfNote') }));
  body.append(licSec);

  body.append(el('section', { class: 'info-section' },
    el('h3', { text: t('secHancom') }),
    el('div', { class: 'hancom-box' }, el('span', { text: t('hancomNotice') })),
    el('p', { class: 'lic-note', text: t('hancomNote') })
  ));

  body.append(el('section', { class: 'info-section' },
    el('h3', { text: t('secTrademark') }),
    el('p', { class: 'note-line', text: t('trademark') })
  ));

  openSheet({ title: t('infoTitle'), content: body, wide: true });
}

/* ============================== 초기화 ============================== */
function registerServiceWorker() {
  if (!('serviceWorker' in navigator)) return;
  if (location.protocol !== 'https:' && location.hostname !== 'localhost' && location.hostname !== '127.0.0.1') return;
  const doReg = () => {
    navigator.serviceWorker.register('./sw.js').catch((e) => {
      console.warn('[peekall] service worker registration failed:', e && e.message ? e.message : e);
    });
  };
  if (document.readyState === 'complete') doReg();
  else window.addEventListener('load', doReg, { once: true });
}

function init() {
  try {
    state.theme = normalizeTheme(localStorage.getItem(THEME_KEY));
  } catch (_) { state.theme = normalizeTheme(null); }

  $('langIconSlot').append(icon('globe', 18));
  $('infoIconSlot').append(icon('info', 18));

  applyTheme();
  document.documentElement.lang = lang;
  document.title = t('docTitle');
  applyTranslations();

  state.recent = loadRecent();
  renderSampleGrid();
  renderFmtChips();
  renderRecent();

  $('btnLang').addEventListener('click', () => setLang(lang === 'ko' ? 'en' : 'ko'));
  $('btnTheme').addEventListener('click', cycleTheme);
  $('btnInfo').addEventListener('click', openInfoSheet);
  $('brandBtn').addEventListener('click', () => {
    if (state.view === 'viewer') requestHome();
    else window.scrollTo({ top: 0, behavior: 'smooth' });
  });
  $('btnOpen').addEventListener('click', () => $('fileInput').click());
  $('fileInput').addEventListener('change', (e) => {
    const f = e.target.files && e.target.files[0];
    e.target.value = '';
    if (f) handlePickedFile(f);
  });
  $('btnClearRecent').addEventListener('click', () => {
    try { localStorage.removeItem(RECENT_KEY); } catch (_) { /* noop */ }
    state.recent = [];
    renderRecent();
    toast(t('recentCleared'));
  });

  // 드래그 앤 드롭
  let dragDepth = 0;
  const hasFiles = (e) => e.dataTransfer && Array.from(e.dataTransfer.types || []).includes('Files');
  window.addEventListener('dragenter', (e) => {
    if (!hasFiles(e)) return;
    e.preventDefault();
    dragDepth++;
    document.body.classList.add('dragging');
  });
  window.addEventListener('dragover', (e) => {
    if (!hasFiles(e)) return;
    e.preventDefault();
    try { e.dataTransfer.dropEffect = 'copy'; } catch (_) { /* noop */ }
  });
  window.addEventListener('dragleave', (e) => {
    if (!hasFiles(e)) return;
    dragDepth = Math.max(0, dragDepth - 1);
    if (dragDepth === 0) document.body.classList.remove('dragging');
  });
  window.addEventListener('drop', (e) => {
    if (!hasFiles(e)) return;
    e.preventDefault();
    dragDepth = 0;
    document.body.classList.remove('dragging');
    const f = e.dataTransfer.files && e.dataTransfer.files[0];
    if (f) handlePickedFile(f);
  });

  window.addEventListener('popstate', () => {
    if (skipNextPop) { skipNextPop = false; return; }
    const d = state.doc;
    if (d && d.ui && d.ui.immersive) { exitImmersive(d, { fromPop: true }); return; }
    if (state.view === 'viewer') closeDoc();
  });

  window.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') {
      if (isImmersive()) { e.preventDefault(); exitImmersive(state.doc); return; }
      closeSheet();
    }
  });

  // v3.1: 브라우저 전체화면이 시스템 쪽(Esc 등)으로 풀리면 몰입 모드도 같이 복귀
  document.addEventListener('fullscreenchange', () => {
    if (!document.fullscreenElement && state.doc && state.doc.ui && state.doc.ui.immersive) {
      exitImmersive(state.doc);
    }
  });

  window.addEventListener('afterprint', () => {
    const r = document.getElementById('printRoot');
    if (r) r.replaceChildren();
  });

  // 절대 죽지 않도록 전역 예외 처리 (로컬 콘솔만 — 외부 전송 없음)
  window.addEventListener('error', (ev) => {
    console.error('[peekall] uncaught error:', ev && (ev.error || ev.message));
  });
  window.addEventListener('unhandledrejection', (ev) => {
    console.error('[peekall] unhandled rejection:', ev && ev.reason);
  });

  // Phase 3: 창 크기가 바뀌면 페이지 보기 배율을 다시 맞춘다
  let resizeTimer = null;
  window.addEventListener('resize', () => {
    if (resizeTimer) clearTimeout(resizeTimer);
    resizeTimer = setTimeout(() => {
      const d = state.doc;
      if (!d || state.view !== 'viewer') return;
      if (d.kind === 'docx' && d._docxPage && d.ui.docxTab === 'page') layoutDocxPage(d);
      if (d.kind === 'hwp' && d._hwpPages && d.ui.hwpTab === 'page') layoutHwpPage(d);
      if (d.kind === 'image' && typeof d._imgLayout === 'function') d._imgLayout();
      if (d.kind === 'hwp' && d.ui.hwpTab === 'prvimage' && typeof d._prvLayout === 'function') d._prvLayout();
    }, 120);
  });

  registerServiceWorker();

  // 자동화 테스트용 읽기 전용 훅 (외부 전송 없음)
  window.__peekall = {
    get lang() { return lang; },
    get theme() { return state.theme; },
    get view() { return state.view; },
    get doc() { return state.doc; },
    state,
    t,
    openSample,
    openBytes,
    saveCopy,
    savePdfCopy,
    doConvert,
    doExtraExport,
    extraExportsFor,
    exportAllPagesPictureResult,
    buildFlowRoot,
    doPrint,
    preparePrint,
    doPrintAll,
    preparePrintAll,
    isImmersive,
    enterImmersive: (d) => enterImmersive(d || state.doc),
    exitImmersive: (d) => exitImmersive(d || state.doc),
    toggleImmersive: (d) => toggleImmersive(d || state.doc),
  };
}

init();
