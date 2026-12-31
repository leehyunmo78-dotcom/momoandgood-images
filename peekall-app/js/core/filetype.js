// 바로뷰(PeekAll) — 파일 형식 판별 (확장자 + 매직바이트 이중 확인)
import { extOf } from './dom.js';
import { AppError, CODES } from './errors.js';

/** 텍스트 종류: 확장자 → 내부 kind */
export const TEXT_EXT_KIND = Object.freeze({
  txt: 'txt', log: 'log', ini: 'ini', cfg: 'cfg',
  md: 'md', markdown: 'md',
  csv: 'csv', tsv: 'tsv',
  srt: 'srt', vtt: 'vtt',
  json: 'json', xml: 'xml',
  yaml: 'yaml', yml: 'yaml',
  html: 'html', htm: 'html',
});

export const IMAGE_EXTS = Object.freeze(['jpg', 'jpeg', 'png', 'webp', 'gif', 'bmp', 'svg']);

/** Phase 2에서 지원하는 오피스 계열 (ZIP 기반 OOXML · HWPX, CFB 기반 XLS/HWP) */
export const OFFICE_ZIP_EXTS = Object.freeze(['docx', 'docm', 'xlsx', 'xlsm', 'pptx', 'pptm', 'hwpx']);
export const OFFICE_CFB_EXTS = Object.freeze(['xls', 'hwp']);
export const OFFICE_EXTS = Object.freeze([...OFFICE_ZIP_EXTS, ...OFFICE_CFB_EXTS, 'ai']);
/** 아직 지원하지 않는 형식 — DVE-105로 정직하게 안내 */
export const PHASE2_EXTS = Object.freeze(['epub', 'rtf', 'odt', 'ods', 'odp']);
/** Phase 3 예정 (현재 없음 — 호환용 상수) */
export const PHASE3_EXTS = Object.freeze([]);
/** 지원 계획 없음 (구형 바이너리 등) */
export const NEVER_EXTS = Object.freeze(['doc', 'ppt', 'djvu', 'mobi', 'exe', 'bat', 'cmd', 'msi', 'dll', 'apk', 'sh', 'js', 'vbs', 'scr', 'com', 'jar']);

export const MIME_BY_EXT = Object.freeze({
  txt: 'text/plain;charset=utf-8', log: 'text/plain;charset=utf-8', ini: 'text/plain;charset=utf-8', cfg: 'text/plain;charset=utf-8',
  md: 'text/markdown;charset=utf-8', csv: 'text/csv;charset=utf-8', tsv: 'text/tab-separated-values;charset=utf-8',
  srt: 'application/x-subrip;charset=utf-8', vtt: 'text/vtt;charset=utf-8',
  json: 'application/json;charset=utf-8', xml: 'application/xml;charset=utf-8',
  yaml: 'application/yaml;charset=utf-8', yml: 'application/yaml;charset=utf-8',
  html: 'text/html;charset=utf-8', htm: 'text/html;charset=utf-8',
  svg: 'image/svg+xml', jpg: 'image/jpeg', jpeg: 'image/jpeg', png: 'image/png', webp: 'image/webp', gif: 'image/gif', bmp: 'image/bmp',
  pdf: 'application/pdf', zip: 'application/zip',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  docm: 'application/vnd.ms-word.document.macroEnabled.12',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  xlsm: 'application/vnd.ms-excel.sheet.macroEnabled.12',
  xls: 'application/vnd.ms-excel',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  pptm: 'application/vnd.ms-powerpoint.presentation.macroEnabled.12',
  hwpx: 'application/hwp+zip',
  hwp: 'application/x-hwp',
  ai: 'application/postscript',
});

export function mimeForExt(ext) {
  return MIME_BY_EXT[String(ext || '').toLowerCase()] || 'application/octet-stream';
}

function startsWith(bytes, arr, offset = 0) {
  if (!bytes || bytes.length < offset + arr.length) return false;
  for (let i = 0; i < arr.length; i++) if (bytes[offset + i] !== arr[i]) return false;
  return true;
}

/** 매직바이트(파일 앞부분)로 실제 형식 추정 */
export function sniffMagic(bytes, ext = '') {
  if (!bytes || bytes.length < 2) return null;
  if (startsWith(bytes, [0x25, 0x50, 0x44, 0x46, 0x2D])) return 'pdf'; // %PDF-
  if (startsWith(bytes, [0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A])) return 'png';
  if (startsWith(bytes, [0xFF, 0xD8, 0xFF])) return 'jpeg';
  if (startsWith(bytes, [0x47, 0x49, 0x46, 0x38])) return 'gif'; // GIF8
  if (startsWith(bytes, [0x52, 0x49, 0x46, 0x46]) && startsWith(bytes, [0x57, 0x45, 0x42, 0x50], 8)) return 'webp';
  if (startsWith(bytes, [0x42, 0x4D]) && bytes.length > 26) return 'bmp';
  if (startsWith(bytes, [0x50, 0x4B, 0x03, 0x04]) || startsWith(bytes, [0x50, 0x4B, 0x05, 0x06]) || startsWith(bytes, [0x50, 0x4B, 0x07, 0x08])) return 'zip';
  if (startsWith(bytes, [0x4D, 0x5A]) && bytes.length >= 64) return 'exe'; // MZ (Windows 실행 파일)
  if (startsWith(bytes, [0x7F, 0x45, 0x4C, 0x46])) return 'exe'; // ELF
  // OLE Compound File Binary (HWP 5.0 · XLS 등)
  if (startsWith(bytes, [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1])) return 'cfb';
  // HWP 3.0 이하 옛 서명 (CFB 아님 → 손상/구형 안내)
  if (startsWith(bytes, [0x48, 0x57, 0x50, 0x20, 0x44, 0x6F, 0x63])) return 'hwp';
  // SVG: 앞부분 텍스트에 <svg
  if (ext === 'svg' || ext === 'xml' || ext === '') {
    const head = decodeHead(bytes, 2048);
    if (/^\s*(?:<\?xml[\s\S]*?\?>\s*)?(?:<!--[\s\S]*?-->\s*)*(?:<!DOCTYPE[^>]*>\s*)?<svg[\s>]/i.test(head)) return 'svg';
  }
  return null;
}

function decodeHead(bytes, n) {
  let s = '';
  const len = Math.min(bytes.length, n);
  for (let i = 0; i < len; i++) s += String.fromCharCode(bytes[i]);
  return s;
}

/** 텍스트처럼 보이는지 (NUL 없음 · 제어문자 비율 낮음) */
export function isProbablyText(bytes) {
  if (!bytes || bytes.length === 0) return true;
  const n = Math.min(bytes.length, 8192);
  let ctrl = 0;
  for (let i = 0; i < n; i++) {
    const b = bytes[i];
    if (b === 0) {
      // UTF-16 BOM이면 텍스트
      if (startsWith(bytes, [0xFF, 0xFE]) || startsWith(bytes, [0xFE, 0xFF])) return true;
      return false;
    }
    if (b < 0x20 && b !== 0x09 && b !== 0x0A && b !== 0x0D && b !== 0x0C) ctrl++;
  }
  return ctrl / n < 0.05;
}

/**
 * 파일 분류
 * @returns {{kind:string, ext:string, plan?:string, warn?:string, subtype?:string}}
 * @throws {AppError} 실행 파일(DVE-106), 알 수 없는 바이너리(DVE-103)
 */
export function classify(name, bytes) {
  const ext = extOf(name);
  const magic = sniffMagic(bytes, ext);

  if (magic === 'exe') throw new AppError(CODES.UNSAFE, 'err.exe');
  if (NEVER_EXTS.includes(ext) && magic === 'exe') throw new AppError(CODES.UNSAFE, 'err.exe');

  // --- Phase 2: 오피스 · 한글 · Illustrator ---
  if (ext === 'ai') {
    if (magic === 'pdf') return { kind: 'pdf', ext: 'ai', subtype: 'ai' };
    return { kind: 'unsupported', ext: 'ai', plan: 'ai' };
  }
  if (OFFICE_ZIP_EXTS.includes(ext)) {
    if (magic !== 'zip') throw new AppError(CODES.CORRUPT, 'err.office.notZip', { ext: '.' + ext });
    if (ext === 'docx' || ext === 'docm') return { kind: 'docx', ext };
    if (ext === 'xlsx' || ext === 'xlsm') return { kind: 'xlsx', ext };
    if (ext === 'pptx' || ext === 'pptm') return { kind: 'pptx', ext };
    if (ext === 'hwpx') return { kind: 'hwpx', ext };
  }
  if (ext === 'xls') {
    if (magic === 'cfb' || magic === 'zip') return { kind: 'xlsx', ext: 'xls', subtype: magic === 'zip' ? 'xlsx' : 'xls' };
    throw new AppError(CODES.CORRUPT, 'err.office.notExcel', { ext: '.xls' });
  }
  if (ext === 'hwp') {
    if (magic === 'cfb') return { kind: 'hwp', ext: 'hwp' };
    throw new AppError(CODES.CORRUPT, 'hwp.invalid', {}, 'HWP 5.0 CFB 아님');
  }
  if (PHASE2_EXTS.includes(ext)) return { kind: 'unsupported', ext, plan: 'phase2' };
  if (PHASE3_EXTS.includes(ext)) return { kind: 'unsupported', ext, plan: 'phase3' };
  if (NEVER_EXTS.includes(ext)) return { kind: 'unsupported', ext, plan: 'never' };

  if (magic === 'pdf') {
    return { kind: 'pdf', ext: ext || 'pdf', subtype: 'pdf', warn: ext && ext !== 'pdf' ? 'magic-mismatch' : null };
  }
  if (magic === 'zip') {
    return { kind: 'zip', ext: ext || 'zip', warn: ext && ext !== 'zip' ? 'magic-mismatch' : null };
  }
  if (['png', 'jpeg', 'gif', 'webp', 'bmp'].includes(magic)) {
    const subtype = magic === 'jpeg' ? 'jpeg' : magic;
    const warn = ext && !IMAGE_EXTS.includes(ext) ? 'magic-mismatch' : null;
    return { kind: 'image', ext: ext || subtype, subtype, warn };
  }
  if (magic === 'svg' || ext === 'svg') {
    return { kind: 'image', ext: 'svg', subtype: 'svg' };
  }
  // 확장자가 PDF·ZIP·이미지인데 매직이 다른 경우: 텍스트로 속이지 않고 손상 파일로 안내(DVE-103)
  if (ext === 'pdf') return { kind: 'pdf', ext: 'pdf', subtype: 'pdf' }; // openBytes에서 %PDF- 확인 후 DVE-103
  if (ext === 'zip') return { kind: 'zip', ext: 'zip' }; // parseZipDirectory가 DVE-103
  if (IMAGE_EXTS.includes(ext)) throw new AppError(CODES.CORRUPT, 'err.DVE-103');
  if (TEXT_EXT_KIND[ext]) {
    return { kind: TEXT_EXT_KIND[ext], ext };
  }
  if (isProbablyText(bytes)) {
    return { kind: 'txt', ext: ext || 'txt', warn: ext ? 'unknown-ext' : 'no-ext' };
  }
  throw new AppError(CODES.CORRUPT, 'err.unsupportedUnknown', { ext: ext || '?' });
}
