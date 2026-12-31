// 바로뷰(PeekAll) — Phase 3: HWP 5.0 A4 페이지 레이아웃 모델 (100% 로컬 · GPL/AGPL 코드 0)
// 본 제품은 한글과컴퓨터의 한글 문서 파일(.hwp) 공개 문서를 참고하여 개발하였습니다.
// 참고: 한글과컴퓨터 「한글 문서 파일 형식 5.0」 공개 문서 —
//   DocInfo(HWPTAG_CHAR_SHAPE · PARA_SHAPE · FACE_NAME · BORDER_FILL · BIN_DATA · ID_MAPPINGS),
//   SECTION(HWPTAG_PAGE_DEF · PARA_HEADER · PARA_TEXT · PARA_CHAR_SHAPE · PARA_LINE_SEG ·
//           CTRL_HEADER('tbl ' · 'gso ') · TABLE · LIST_HEADER(셀) · SHAPE_COMPONENT_PICTURE),
//   PrvImage / BinData 스트림.
// 이 모듈은 "그리기 좋은 모델"만 만든다. DOM 구성은 app.js가 textContent만으로 한다(innerHTML 0).
import { inflateSync, unzlibSync } from '../../vendor/fflate/fflate.esm.js';
import { readCfbStreams, __hwpInternals } from './hwp.js';
import { readImageSize } from './imageinfo.js';
import { LIMITS } from './limits.js';

const { parseRecords, buildTree } = __hwpInternals;

const TAG = {
  DOC_PROPS: 0x10, ID_MAPPINGS: 0x11, BIN_DATA: 0x12, FACE_NAME: 0x13, BORDER_FILL: 0x14, CHAR_SHAPE: 0x15,
  PARA_SHAPE: 0x19,
  PARA_HEADER: 0x42, PARA_TEXT: 0x43, PARA_CHAR_SHAPE: 0x44, PARA_LINE_SEG: 0x45, CTRL_HEADER: 0x47,
  LIST_HEADER: 0x48, PAGE_DEF: 0x49, SHAPE_COMPONENT: 0x4C, TABLE: 0x4D, SHAPE_COMPONENT_PICTURE: 0x55,
};

// HWPUNIT: 1/7200 inch = 1/100 pt
export const HWPUNIT_PER_PT = 100;
const DEFAULT_PAGE_DEF = { w: 59528, h: 84188, ml: 2835, mr: 2835, mt: 2835, mb: 2835, header: 1417, footer: 1417, gutter: 0, landscape: false };
const MAX_PAGES = 300;
const MAX_ITEMS_PER_PAGE = 5000;
const MAX_LAYOUT_TABLES = 400;
const MAX_CELLS = 4000;
const MAX_IMAGE_BYTES = 20 * 1024 * 1024;
const MAX_PRVIMAGE_BYTES = 16 * 1024 * 1024;

const u16 = (b, o) => (o >= 0 && o + 1 < b.length ? (b[o] | (b[o + 1] << 8)) >>> 0 : 0);
const u32 = (b, o) => (o >= 0 && o + 3 < b.length ? (b[o] | (b[o + 1] << 8) | (b[o + 2] << 16) | (b[o + 3] << 24)) >>> 0 : 0);
const i32 = (b, o) => { const v = u32(b, o); return v > 0x7FFFFFFF ? v - 0x100000000 : v; };

export function hwpDecompress(data) {
  if (!data || data.length === 0) return new Uint8Array(0);
  let out = null;
  try { out = inflateSync(data); } catch (_) {
    try { out = unzlibSync(data); } catch (_e) { return null; }
  }
  return out;
}

function readWStr(d, off) {
  if (off + 2 > d.length) return null;
  const len = u16(d, off);
  if (len > 4096 || off + 2 + len * 2 > d.length) return null;
  let s = '';
  for (let i = 0; i < len; i++) s += String.fromCharCode(u16(d, off + 2 + i * 2));
  return { str: s, next: off + 2 + len * 2 };
}

/* ============================== DocInfo ============================== */
function parseCharShape(d) {
  const fontId = []; for (let i = 0; i < 7; i++) fontId.push(u16(d, i * 2));
  const fontScale = []; for (let i = 0; i < 7; i++) fontScale.push(d.length > 14 + i ? d[14 + i] : 100);
  const fontSpacing = []; for (let i = 0; i < 7; i++) fontSpacing.push(d.length > 21 + i ? (d[21 + i] << 24) >> 24 : 0);
  const fontRatio = []; for (let i = 0; i < 7; i++) fontRatio.push(d.length > 28 + i ? d[28 + i] : 100);
  const fontLocation = []; for (let i = 0; i < 7; i++) fontLocation.push(d.length > 35 + i ? (d[35 + i] << 24) >> 24 : 0);
  const baseSize = u32(d, 42) || 1000;
  const attr = u32(d, 46);
  const color = u32(d, 52);
  const underlineColor = u32(d, 56);
  const shadeColor = u32(d, 60);
  return {
    fontId, fontScale, fontSpacing, fontRatio, fontLocation, baseSize, attr, color, underlineColor, shadeColor,
    bold: !!(attr & 0x2), italic: !!(attr & 0x1),
    underline: ((attr >> 2) & 0x3) !== 0,
    strike: ((attr >> 18) & 0x7) !== 0,
    superscript: !!(attr & (1 << 15)), subscript: !!(attr & (1 << 16)),
  };
}

function parseParaShape(d) {
  const attr = u32(d, 0);
  const align = (attr >> 2) & 0x7;
  const lineSpacingOld = i32(d, 24);
  const lineSpacing = d.length >= 54 ? i32(d, 50) : lineSpacingOld;
  return {
    attr, align,
    leftMargin: i32(d, 4), rightMargin: i32(d, 8), indent: i32(d, 12),
    spaceBefore: i32(d, 16), spaceAfter: i32(d, 20), lineSpacing,
    pageBreakBefore: !!(attr & (1 << 19)),
  };
}

function parseBorderFill(d) {
  if (d.length < 32) return null;
  // 테두리 4종은 6바이트씩(종류 1 · 굵기 1 · 색 4) 왼쪽·오른쪽·위·아래 순서 (hwp.js·hwplib와 동일한 실제 레이아웃)
  const side = (i) => ({ type: d[2 + i * 6] || 0, width: d[3 + i * 6] || 0, color: u32(d, 4 + i * 6) & 0xFFFFFF });
  const fillType = u32(d, 32);
  const bg = (fillType & 1) ? (u32(d, 36) & 0xFFFFFF) : null;
  return { left: side(0), right: side(1), top: side(2), bottom: side(3), bg, fillType };
}

function parseBinDataRecord(d) {
  if (d.length < 4) return null;
  const props = u16(d, 0);
  const type = props & 0xF;
  if (type !== 1) return null; // 0=외부 연결(읽지 않음), 2=OLE 저장소(그림 아님)
  let p = 2;
  const id = u16(d, p); p += 2;
  const ext = readWStr(d, p);
  return { id, ext: ext ? ext.str.toLowerCase() : '' };
}

function parseDocInfo(streams, compressed) {
  const info = {
    sectionSize: 1, faceNames: [], charShapes: [], paraShapes: [], borderFills: [], binData: [],
    fontCounts: [],
  };
  const raw0 = streams.get('docinfo');
  if (!raw0 || !raw0.length) return info;
  let raw = raw0;
  if (compressed) { raw = hwpDecompress(raw0); if (!raw) return info; }
  const tree = buildTree(parseRecords(raw));
  const visit = (node) => {
    for (const c of node.children || []) {
      try {
        if (c.tag === TAG.DOC_PROPS && c.data.length >= 2) {
          info.sectionSize = Math.max(1, u16(c.data, 0));
        } else if (c.tag === TAG.ID_MAPPINGS) {
          const n = Math.min(18, Math.floor(c.data.length / 4));
          for (let i = 0; i < n; i++) info.fontCounts.push(u32(c.data, i * 4));
        } else if (c.tag === TAG.FACE_NAME) {
          const r = readWStr(c.data, 1); // 1바이트 속성 뒤에 이름
          info.faceNames.push(r ? r.str : '');
        } else if (c.tag === TAG.CHAR_SHAPE) {
          info.charShapes.push(parseCharShape(c.data));
        } else if (c.tag === TAG.PARA_SHAPE) {
          info.paraShapes.push(parseParaShape(c.data));
        } else if (c.tag === TAG.BORDER_FILL) {
          const bf = parseBorderFill(c.data); if (bf) info.borderFills.push(bf);
        } else if (c.tag === TAG.BIN_DATA) {
          const bd = parseBinDataRecord(c.data); if (bd) info.binData.push(bd);
        }
      } catch (_) { /* 레코드 하나 실패는 건너뜀 */ }
      visit(c);
    }
  };
  visit(tree);
  return info;
}

/* ============================== Section: 텍스트 유닛 ============================== */
function decodeUnits(data, nChars) {
  const out = [];
  let i = 0;
  let idx = 0;
  const maxIdx = Number.isFinite(nChars) && nChars > 0 ? nChars : 1e9;
  while (i + 1 < data.length && idx < maxIdx && out.length < 200000) {
    const code = data[i] | (data[i + 1] << 8);
    if (code === 0) { out.push({ idx, text: '', code }); idx += 1; i += 2; continue; }
    if (code === 13) { out.push({ idx, text: '', code, paraEnd: true }); idx += 1; i += 2; continue; }
    if (code === 10) { out.push({ idx, text: '\n', code, lineBreak: true }); idx += 1; i += 2; continue; }
    if (code === 24) { out.push({ idx, text: '-', code }); idx += 1; i += 2; continue; }
    if (code === 30 || code === 31) { out.push({ idx, text: ' ', code, nbsp: code === 30 }); idx += 1; i += 2; continue; }
    if (code >= 32) { out.push({ idx, text: String.fromCharCode(code), code }); idx += 1; i += 2; continue; }
    if (code === 9) { out.push({ idx, text: '\t', code, tab: true }); idx += 8; i += 16; continue; }
    if (code === 4 || code === 5 || code === 6 || code === 7 || code === 8 || code === 19 || code === 20) {
      out.push({ idx, text: '', code });
      idx += 8; i += 16; continue;
    }
    if (code === 1 || code === 2 || code === 3 || code === 11 || code === 12 || code === 14 || code === 15 || code === 16 ||
        code === 17 || code === 18 || code === 21 || code === 22 || code === 23) {
      // 확장 컨트롤: 8 WCHAR. 앞 4바이트(코드 뒤)에 컨트롤 ID가 거꾸로 저장됨 (예: 20 6C 62 74 → 'tbl ')
      let cid = '';
      if (i + 6 < data.length) cid = String.fromCharCode(data[i + 5], data[i + 4], data[i + 3], data[i + 2]);
      out.push({ idx, text: '', code, ctrl: true, ctrlId: cid });
      idx += 8; i += 16; continue;
    }
    // 그 밖의 예약 제어문자(25~29 등)는 1 WCHAR
    out.push({ idx, text: '', code });
    idx += 1; i += 2;
  }
  return out;
}

function shapeAt(csPairs, idx) {
  // csPairs: [[startIdx, shapeId], ...] 오름차순
  let found = 0;
  for (let k = 0; k < csPairs.length; k++) {
    if (csPairs[k][0] <= idx) found = csPairs[k][1]; else break;
  }
  return found;
}

function unitsToRuns(units, csPairs) {
  const runs = [];
  for (const u of units) {
    if (!u.text) continue; // 컨트롤·문단끝 등은 글자 아님
    const s = shapeAt(csPairs, u.idx);
    const last = runs[runs.length - 1];
    const ch = u.tab ? '\t' : (u.nbsp ? ' ' : u.text);
    if (last && last.s === s) last.t += ch;
    else runs.push({ t: ch, s });
  }
  return runs;
}

function parseSegs(data) {
  const out = [];
  for (let k = 0; k + 36 <= data.length && out.length < 5000; k += 36) {
    out.push({
      start: u32(data, k),
      y: i32(data, k + 4),
      height: i32(data, k + 8),
      textHeight: i32(data, k + 12),
      baseGap: i32(data, k + 16),
      lineSpacing: i32(data, k + 20),
      x: i32(data, k + 24),
      width: i32(data, k + 28),
      flags: u32(data, k + 32),
    });
  }
  return out;
}

function parseParaShapeRef(node) {
  const hdr = node.data || new Uint8Array(0);
  return {
    nChars: u32(hdr, 0) & 0x7FFFFFFF,
    ctrlMask: u32(hdr, 4),
    paraShapeId: u16(hdr, 8),
    breakKind: hdr.length > 11 ? hdr[11] : 0,
  };
}

function collectParaChildren(node) {
  let textNode = null;
  const csPairs = [];
  const segs = [];
  const ctrls = [];
  for (const c of node.children || []) {
    if (c.tag === TAG.PARA_TEXT) { if (!textNode) textNode = c; }
    else if (c.tag === TAG.PARA_CHAR_SHAPE) {
      for (let k = 0; k + 8 <= c.data.length; k += 8) csPairs.push([u32(c.data, k), u32(c.data, k + 4)]);
    } else if (c.tag === TAG.PARA_LINE_SEG) {
      segs.push(...parseSegs(c.data));
    } else if (c.tag === TAG.CTRL_HEADER) {
      ctrls.push(c);
    }
  }
  return { textNode, csPairs, segs, ctrls };
}

function ctrlName(node) {
  const d = node.data || new Uint8Array(0);
  if (d.length < 4) return '';
  return String.fromCharCode(d[3], d[2], d[1], d[0]);
}

/* ============================== 표 ============================== */
function parseCellHeader(node, colCount, rowCount) {
  const d = node.data || new Uint8Array(0);
  if (d.length < 24) return null;
  // LIST_HEADER: 문단 수(i16 또는 i32) + 속성(u32) + 셀 옵션(26바이트)
  const opts = [];
  if (d.length >= 34) opts.push(8);
  if (d.length >= 32) opts.push(6);
  opts.push(8);
  let chosen = null;
  for (const off of opts) {
    if (off + 26 > d.length + 2) continue;
    const col = u16(d, off), row = u16(d, off + 2), cs = u16(d, off + 4), rs = u16(d, off + 6);
    if (col < colCount && row < rowCount && cs >= 1 && cs <= 64 && rs >= 1 && rs <= 500) {
      chosen = { off, col, row, colSpan: cs, rowSpan: rs };
      break;
    }
  }
  if (!chosen) return null;
  const off = chosen.off;
  const w = u32(d, off + 8), h = u32(d, off + 12);
  const pad = [u16(d, off + 16), u16(d, off + 18), u16(d, off + 20), u16(d, off + 22)]; // 좌, 위, 우, 아래
  const bfId = u16(d, off + 24);
  const paraNodes = (node.children || []).filter((c) => c.tag === TAG.PARA_HEADER);
  return { col: chosen.col, row: chosen.row, colSpan: chosen.colSpan, rowSpan: chosen.rowSpan, w, h, pad, bfId, paraNodes };
}

function cellParagraphLines(pNode, info) {
  const ref = parseParaShapeRef(pNode);
  const ps = info.paraShapes[ref.paraShapeId] || null;
  const { textNode, csPairs, segs } = collectParaChildren(pNode);
  const units = textNode ? decodeUnits(textNode.data, ref.nChars) : [];
  const lines = [];
  if (segs.length) {
    for (let i = 0; i < segs.length; i++) {
      const a = segs[i].start;
      const b = i + 1 < segs.length ? segs[i + 1].start : Infinity;
      const sl = units.filter((u) => u.idx >= a && u.idx < b);
      lines.push({ runs: unitsToRuns(sl, csPairs), h: Math.max(1, segs[i].height || 0) });
    }
  } else {
    let cur = [];
    for (const u of units) {
      if (u.lineBreak) { lines.push({ runs: unitsToRuns(cur, csPairs), h: 0 }); cur = []; }
      else if (!u.paraEnd) cur.push(u);
    }
    if (cur.length) lines.push({ runs: unitsToRuns(cur, csPairs), h: 0 });
  }
  return { align: ps ? ps.align : 0, lines: lines.filter((l) => l.runs.length > 0 || lines.length <= 1) };
}

function parseTableControl(ctrlNode, ctx) {
  const { info } = ctx;
  const children = ctrlNode.children || [];
  const tableNode = children.find((c) => c.tag === TAG.TABLE);
  if (!tableNode || tableNode.data.length < 8) return null;
  const d = tableNode.data;
  const rowCount = u16(d, 4);
  const colCount = u16(d, 6);
  if (!rowCount || !colCount || rowCount > 400 || colCount > 80) return null;
  const cells = [];
  let cur = null;
  for (const ch of children) {
    if (ch === tableNode) continue;
    if (ch.tag === TAG.LIST_HEADER) {
      cur = parseCellHeader(ch, colCount, rowCount);
      if (cur) cells.push(cur);
      continue;
    }
    if (ch.tag === TAG.PARA_HEADER) {
      if (cur) cur.paraNodes.push(ch);
    }
  }
  if (!cells.length || cells.length > MAX_CELLS) return null;
  // 그리드 (병합 셀 자리 표시)
  const grid = Array.from({ length: rowCount }, () => Array(colCount).fill(null));
  for (const c of cells) {
    const rEnd = Math.min(rowCount, c.row + c.rowSpan);
    const cEnd = Math.min(colCount, c.col + c.colSpan);
    for (let r = c.row; r < rEnd; r++) for (let cc = c.col; cc < cEnd; cc++) grid[r][cc] = c;
  }
  const rowHeights = Array.from({ length: rowCount }, () => 0);
  const colWidths = Array.from({ length: colCount }, () => 0);
  for (const c of cells) {
    if (c.rowSpan === 1) rowHeights[c.row] = Math.max(rowHeights[c.row], c.h || 0);
    if (c.colSpan === 1) colWidths[c.col] = Math.max(colWidths[c.col], c.w || 0);
  }
  // 열 폭을 모르는 경우(병합) 균등 배분
  const knownSum = colWidths.reduce((a, b) => a + b, 0);
  const totalW = u32(ctrlNode.data, 16) || knownSum || colCount * 2000;
  const avg = Math.max(400, Math.round((totalW - knownSum) / Math.max(1, colWidths.filter((w) => !w).length)));
  for (let i = 0; i < colCount; i++) if (!colWidths[i]) colWidths[i] = avg > 400 ? Math.max(400, Math.min(avg, totalW)) : 2000;
  for (let r = 0; r < rowCount; r++) if (!rowHeights[r]) rowHeights[r] = 1000;
  const tableH = u32(ctrlNode.data, 20) || rowHeights.reduce((a, b) => a + b, 0);
  const tableW = totalW;
  const borderFillID = u16(d, 18 + rowCount * 2); // 표 기본 테두리/배경 (셀에 지정이 없을 때)
  // 병합 셀 처리: rowSpan>1 셀은 rowHeights 합으로 높이 보정
  const rows = [];
  for (let r = 0; r < rowCount; r++) {
    const row = [];
    for (let c = 0; c < colCount; c++) {
      const cell = grid[r][c];
      if (!cell || cell.row !== r || cell.col !== c) continue;
      const paras = [];
      for (const pn of cell.paraNodes.slice(0, 200)) {
        try { paras.push(cellParagraphLines(pn, info)); } catch (_) { /* 셀 문단 하나 무시 */ }
      }
      row.push({
        col: cell.col, row: cell.row, colSpan: Math.min(cell.colSpan, colCount - cell.col), rowSpan: Math.min(cell.rowSpan, rowCount - cell.row),
        w: cell.w, h: cell.h, pad: cell.pad, bf: cell.bfId === 0 ? null : cell.bfId - 1,
        align: paras.length ? paras[0].align : 1, paras,
      });
    }
    rows.push(row);
  }
  return { rowCount, colCount, rows, rowHeights, colWidths, width: tableW, height: tableH, borderFillID };
}

/* ============================== 그림 (BinData) ============================== */
const IMG_SNIFF = [
  ['image/png', (b, o) => b[o] === 0x89 && b[o + 1] === 0x50 && b[o + 2] === 0x4E && b[o + 3] === 0x47],
  ['image/jpeg', (b, o) => b[o] === 0xFF && b[o + 1] === 0xD8 && b[o + 2] === 0xFF],
  ['image/gif', (b, o) => b[o] === 0x47 && b[o + 1] === 0x49 && b[o + 2] === 0x46 && b[o + 3] === 0x38],
  ['image/bmp', (b, o) => b[o] === 0x42 && b[o + 1] === 0x4D],
  ['image/webp', (b, o) => b[o] === 0x52 && b[o + 1] === 0x49 && b[o + 2] === 0x46 && b[o + 3] === 0x46 && b[o + 8] === 0x57 && b[o + 9] === 0x45 && b[o + 10] === 0x42 && b[o + 11] === 0x50],
];
function sniffMime(b) {
  if (!b || b.length < 12) return '';
  for (const [mime, test] of IMG_SNIFF) if (test(b, 0)) return mime;
  return '';
}
function mimeFromExt(ext) {
  const e = String(ext || '').toLowerCase();
  if (e === 'png') return 'image/png';
  if (e === 'jpg' || e === 'jpeg') return 'image/jpeg';
  if (e === 'gif') return 'image/gif';
  if (e === 'bmp') return 'image/bmp';
  if (e === 'webp') return 'image/webp';
  return '';
}

function loadBinImage(bd, streams, compressed, ctx) {
  const ext = (bd.ext || '').toLowerCase();
  const mime = mimeFromExt(ext);
  if (!mime) return null; // OLE·알 수 없는 형식은 표시하지 않음 (SVG 등 활성 형식 차단)
  const key = `bin${String(bd.id).padStart(4, '0')}.${ext}`;
  if (ctx.imageByBin.has(bd.id)) return ctx.imageByBin.get(bd.id);
  const raw = streams.get(`bindata/${key}`.toLowerCase());
  if (!raw || !raw.length || raw.length > MAX_IMAGE_BYTES) { ctx.imageByBin.set(bd.id, null); return null; }
  let bytes = raw;
  const sniffRaw = sniffMime(raw);
  if (!sniffRaw) {
    const dec = compressed ? hwpDecompress(raw) : null;
    if (dec && dec.length && dec.length <= MAX_IMAGE_BYTES) bytes = dec;
  }
  const realMime = sniffMime(bytes) || mime;
  if (!realMime || !/^image\/(png|jpeg|gif|bmp|webp)$/.test(realMime)) { ctx.imageByBin.set(bd.id, null); return null; }
  const sub = realMime === 'image/jpeg' ? 'jpeg' : realMime.split('/')[1];
  const size = readImageSize(bytes, sub);
  if (size && size.width && size.height && size.width * size.height > LIMITS.MAX_IMAGE_PIXELS) { ctx.imageByBin.set(bd.id, null); return null; }
  const img = { key, binId: bd.id, bytes, mime: realMime, width: size ? size.width : null, height: size ? size.height : null, alt: '' };
  ctx.images.push(img);
  ctx.imageByBin.set(bd.id, img);
  return img;
}

function parsePictureControl(ctrlNode, ctx) {
  const { info } = ctx;
  const d = ctrlNode.data || new Uint8Array(0);
  const props = u32(d, 4);
  const inline = !!(props & 1);
  const vertRelTo = (props >> 3) & 0x3;  // 0 paper, 1 page, 2 paragraph
  const horzRelTo = (props >> 8) & 0x3;  // 0/1 page, 2 column, 3 paragraph
  const vOff = i32(d, 8);
  const hOff = i32(d, 12);
  let w = u32(d, 16);
  let h = u32(d, 20);
  let binId = 0;
  for (const c of ctrlNode.children || []) {
    if (c.tag !== TAG.SHAPE_COMPONENT) continue;
    if (!w || !h) {
      w = w || u32(c.data, 24);
      h = h || u32(c.data, 28);
    }
    const walk = (n) => {
      for (const k of n.children || []) {
        if (k.tag === TAG.SHAPE_COMPONENT_PICTURE) {
          const id = u16(k.data, 71);
          if (id > 0) binId = id;
        } else walk(k);
      }
    };
    walk(c);
  }
  if (!binId || !w || !h) return null;
  const bd = info.binData[binId - 1];
  if (!bd) return null;
  const img = loadBinImage(bd, ctx.streams, ctx.compressed, ctx);
  if (!img) return null;
  const absolute = !inline && vertRelTo <= 1 && horzRelTo <= 1;
  return { kind: 'image', x: hOff, y: vOff, w, h, key: img.key, absolute, inline };
}

/* ============================== 본문 조립 ============================== */
function newPage() {
  return { items: [], bottom: 0 };
}

function pageHeightFor(styles) { return styles; }

function buildLayoutFromSections(streams, compressed, info, images, ctx) {
  const pages = [];
  let curPage = newPage();
  let curY = 0;       // 본문 영역 기준 누적 y (HWPUNIT)
  let pageHasContent = false;
  let pageDef = null;
  let pageDefSeen = false;
  let lineCount = 0, paraCount = 0, tableCount = 0, imageCount = 0, realLines = 0;
  let truncated = false;

  const textH = (pd) => Math.max(2000, pd.h - pd.mt - pd.mb);
  const textW = (pd) => Math.max(2000, pd.w - pd.ml - pd.mr);
  const pushPage = () => { pages.push(curPage); curPage = newPage(); curY = 0; pageHasContent = false; };
  const newPageIfNeeded = () => { if (pageHasContent) pushPage(); };

  const sections = Array.from(streams.keys())
    .filter((k) => /^bodytext\/section\d+$/.test(k))
    .sort((a, b) => parseInt(a.match(/(\d+)$/)[1], 10) - parseInt(b.match(/(\d+)$/)[1], 10));

  for (const secName of sections) {
    if (pages.length >= MAX_PAGES) { truncated = true; break; }
    let raw = streams.get(secName);
    if (!raw || !raw.length) continue;
    if (compressed) { raw = hwpDecompress(raw); if (!raw) continue; }
    const tree = buildTree(parseRecords(raw));
    // 이 섹션의 PAGE_DEF 찾기
    let pd = null;
    const findPd = (node) => {
      for (const c of node.children || []) {
        if (c.tag === TAG.PAGE_DEF && c.data.length >= 36) {
          pd = {
            w: u32(c.data, 0) || DEFAULT_PAGE_DEF.w, h: u32(c.data, 4) || DEFAULT_PAGE_DEF.h,
            ml: u32(c.data, 8), mr: u32(c.data, 12), mt: u32(c.data, 16), mb: u32(c.data, 20),
            header: u32(c.data, 24), footer: u32(c.data, 28), gutter: u32(c.data, 32),
            landscape: !!(u32(c.data, 36) & 1),
          };
          return true;
        }
        if (findPd(c)) return true;
      }
      return false;
    };
    findPd(tree);
    if (pd) { pageDef = pd; pageDefSeen = true; } else if (!pageDef) { pd = { ...DEFAULT_PAGE_DEF }; pageDef = pd; }
    const S = pd;

    for (const node of tree.children) {
      if (node.tag !== TAG.PARA_HEADER) continue;
      if (pages.length >= MAX_PAGES) { truncated = true; break; }
      const ref = parseParaShapeRef(node);
      const ps = info.paraShapes[ref.paraShapeId] || null;
      const align = ps ? ps.align : 0;
      const { textNode, csPairs, segs, ctrls } = collectParaChildren(node);
      const units = textNode ? decodeUnits(textNode.data, ref.nChars) : [];
      // 문단 앞 쪽 나누기
      if (((ref.breakKind & 4) || (ps && ps.pageBreakBefore)) && pageHasContent) newPageIfNeeded();

      // 줄 만들기: LINE_SEG가 있으면 그 줄 경계(문자 위치)를 따르고, 없으면 줄바꿈(10)으로 나눈다.
      const lines = [];
      if (segs.length) {
        for (let i = 0; i < segs.length; i++) {
          const a = segs[i].start;
          const b = i + 1 < segs.length ? segs[i + 1].start : Infinity;
          const sl = units.filter((u) => u.idx >= a && u.idx < b);
          lines.push({
            units: sl, runs: unitsToRuns(sl, csPairs),
            height: Math.max(200, segs[i].height || 0), spacing: segs[i].lineSpacing || 0,
            firstOfPage: !!(segs[i].flags & 1),
          });
        }
      } else {
        let cur = [];
        const flush = () => {
          const maxSize = cur.reduce((mx, u) => Math.max(mx, (info.charShapes[shapeAt(csPairs, u.idx)] || {}).baseSize || 1000), 0);
          lines.push({ units: cur, runs: unitsToRuns(cur, csPairs), height: 0, spacing: 0, est: maxSize, firstOfPage: false });
          cur = [];
        };
        for (const u of units) {
          if (u.paraEnd) break;
          if (u.lineBreak) { flush(); continue; }
          cur.push(u);
        }
        if (cur.length) flush();
      }

      // 컨트롤(표·그림) 앵커를 줄에 매단다: 텍스트의 확장 컨트롤 순서 = CTRL_HEADER 자식 순서
      const ctrlUnits = units.filter((u) => u.ctrl);
      const lineControls = new Map(); // lineIndex -> [ctrlUnit,...]
      if (ctrlUnits.length) {
        lines.forEach((ln, li) => {
          for (const u of ctrlUnits) if (ln.units.includes(u)) { if (!lineControls.has(li)) lineControls.set(li, []); lineControls.get(li).push(u); }
        });
      }
      let ctrlIdx = 0;
      const emitControls = (li) => {
        const us = lineControls.get(li);
        if (!us) return;
        for (const u of us) {
          const ctl = ctrls[ctrlIdx++];
          if (!ctl) continue;
          const name = ctrlName(ctl);
          if (name === 'tbl ') {
            if (tableCount >= MAX_LAYOUT_TABLES) continue;
            const tbl = parseTableControl(ctl, ctx);
            if (!tbl) continue;
            const itemH = Math.max(tbl.height, tbl.rowHeights.reduce((a, b) => a + b, 0));
            // 표가 현재 쪽에 다 들어가지 않으면 다음 쪽으로
            if (pageHasContent && curY > 0 && curY + itemH > textH(S)) newPageIfNeeded();
            const item = { kind: 'table', y: curY, h: itemH, w: Math.min(tbl.width, textW(S)), x: 0, ...tbl };
            curPage.items.push(item);
            curY += itemH + Math.round((tbl.rowCount || 1) * 0);
            pageHasContent = true; tableCount++;
          } else if (name === 'gso ') {
            const img = parsePictureControl(ctl, ctx);
            if (!img) continue;
            if (img.absolute) {
              curPage.items.push({ ...img, y: img.y - S.mt, x: img.x - S.ml });
              pageHasContent = true; imageCount++;
            } else {
              if (pageHasContent && curY > 0 && curY + img.h > textH(S)) newPageIfNeeded();
              curPage.items.push({ ...img, y: curY, x: Math.max(0, img.x) });
              curY += img.h + 300;
              pageHasContent = true; imageCount++;
            }
          }
        }
      };

      lines.forEach((ln, li) => {
        const hasText = ln.runs.length > 0;
        if (hasText) {
          if (segs.length) realLines++;
          const h = ln.height || Math.round((ln.est || 1000) * 1.5);
          if (ln.firstOfPage && pageHasContent) newPageIfNeeded();
          if (pageHasContent && curY > 0 && curY + h > textH(S)) newPageIfNeeded();
          const lineW = textW(S);
          curPage.items.push({
            kind: 'line', y: curY, h, x: 0, w: lineW, align,
            runs: ln.runs,
          });
          curY += Math.max(Math.round(h * 0.55), h + (ln.spacing || 0));
          pageHasContent = true; lineCount++;
        }
        emitControls(li);
        if (curPage.items.length > MAX_ITEMS_PER_PAGE) { truncated = true; }
      });
      paraCount++;
      // 줄이 없고 컨트롤도 없는 빈 문단 (hwp.js 셀 문단 아님) — 높이만 소폭 반영
      if (!lines.length && !ctrlUnits.length) {
        const h = ps ? Math.max(400, Math.min(2400, 1000 + (ps.spaceAfter || 0))) : 1000;
        curY += h; pageHasContent = true;
      }
      // 문단 뒤 여백 (paraShape.spaceAfter, 1/14400 inch 단위 → HWPUNIT*2 가 공식 문서 표기)
      if (ps && ps.spaceAfter > 0) curY += Math.min(ps.spaceAfter, 4000);
    }
  }

  // 마지막 쪽에 내용이 있으면 추가
  if (curPage.items.length || !pages.length) pages.push(curPage);
  return { pages, pageDef, pageDefSeen, lineCount, paraCount, tableCount, imageCount, realLines, truncated };
}

/* ============================== PrvImage ============================== */
function readPrvImage(streams) {
  const raw = streams.get('prvimage');
  if (!raw || raw.length < 16 || raw.length > MAX_PRVIMAGE_BYTES) return null;
  let mime = sniffMime(raw);
  let off = 0;
  if (!mime) { mime = sniffMime(raw.subarray(1)); if (mime) off = 1; }
  if (!mime) return null;
  const bytes = off ? raw.subarray(off) : raw;
  const sub = mime === 'image/jpeg' ? 'jpeg' : mime.split('/')[1];
  const size = readImageSize(bytes, sub);
  if (size && size.width && size.height && size.width * size.height > LIMITS.MAX_IMAGE_PIXELS) return null;
  return { bytes, mime, width: size ? size.width : null, height: size ? size.height : null };
}

/* ============================== 공개 API ============================== */
/**
 * HWP 5.0 바이트 → A4 페이지 레이아웃 모델
 * @returns {null | {available:boolean, reason?:string, pageDef:object, pages:Array, charShapes:Array, paraShapes:Array,
 *   borderFills:Array, fonts:Array, images:Array, prvImage:object|null, stats:object}}
 */
export function buildHwpLayout(bytes) {
  let streams;
  try { streams = readCfbStreams(bytes); } catch (_) { return null; }
  const fh = streams.get('fileheader');
  if (!fh || fh.length < 40) return null;
  const compressed = !!(u32(fh, 36) & 1);
  const info = parseDocInfo(streams, compressed);
  const ctx = { info, streams, compressed, images: [], imageByBin: new Map() };
  let built = null;
  try {
    built = buildLayoutFromSections(streams, compressed, info, ctx.images, ctx);
  } catch (_) {
    built = null;
  }
  const prvImage = readPrvImage(streams);
  if (!built) {
    return {
      available: false, reason: 'layout-failed', pageDef: null, pages: [], charShapes: info.charShapes, paraShapes: info.paraShapes,
      borderFills: info.borderFills, fonts: info.faceNames, images: ctx.images, prvImage, stats: { pages: 0, lines: 0, paragraphs: 0, tables: 0, images: ctx.images.length },
    };
  }
  const hasContent = built.pages.some((p) => p.items.length > 0);
  // PAGE_DEF도, 줄 정보(PARA_LINE_SEG)도 없는 파일은 A4 레이아웃을 알 수 없으므로 간편 읽기로 정직하게 대체한다.
  const available = hasContent && (built.pageDefSeen || built.realLines > 0);
  return {
    available, reason: available ? undefined : (hasContent ? 'no-layout' : 'no-content'),
    pageDef: built.pageDef, pages: built.pages,
    charShapes: info.charShapes, paraShapes: info.paraShapes, borderFills: info.borderFills,
    fonts: info.faceNames, fontCounts: info.fontCounts, images: ctx.images, prvImage,
    stats: {
      pages: built.pages.length, lines: built.lineCount, paragraphs: built.paraCount, tables: built.tableCount,
      images: built.imageCount, truncated: built.truncated, hasPageDef: built.pageDefSeen, realLines: built.realLines,
    },
  };
}

export const __layoutInternals = { parseCharShape, parseParaShape, parseBorderFill, decodeUnits, parseSegs, readPrvImage };
