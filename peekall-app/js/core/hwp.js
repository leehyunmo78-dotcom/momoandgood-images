// 바로뷰(PeekAll) — HWP 5.0 바이너리(CFB + zlib) 순수 JS 리더 (GPL/AGPL 코드 0)
// 본 제품은 한글과컴퓨터의 한글 문서 파일(.hwp) 공개 문서를 참고하여 개발하였습니다.
// 참고: 한글과컴퓨터 「한글 문서 파일 형식 5.0」 공개 문서(문단 제어문자·레코드 구조·표 개체).
// 구현 범위: Compound File Binary(CFB) 컨테이너 → FileHeader → BodyText/Section* (raw Deflate)
//            → HWPTAG_PARA_HEADER / PARA_TEXT / CTRL_HEADER('tbl ') / TABLE / LIST_HEADER(셀)
//            → 본문 문단 + 기본 표. 실패/빈 본문이면 PrvText 미리보기로 정직하게 대체.
import { inflateSync, unzlibSync } from '../../vendor/fflate/fflate.esm.js';
import { AppError, CODES } from './errors.js';

const CFB_SIG = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
const ENDOFCHAIN = 0xFFFFFFFE;
const FREESECT = 0xFFFFFFFF;
const FATSECT = 0xFFFFFFFD;
const DIFSECT = 0xFFFFFFFC;
const MAX_STREAM_BYTES = 120 * 1024 * 1024;
const MAX_STREAM_SECTORS = 300000;
const HWP_MAX_PARAS = 20000;

function u16(b, o) { return (b[o] | (b[o + 1] << 8)) >>> 0; }
function u32(b, o) { return (b[o] | (b[o + 1] << 8) | (b[o + 2] << 16) | (b[o + 3] << 24)) >>> 0; }

function hasCfbSig(bytes) {
  if (!bytes || bytes.length < 512) return false;
  for (let i = 0; i < CFB_SIG.length; i++) if (bytes[i] !== CFB_SIG[i]) return false;
  return true;
}

function cfbError(detail) {
  return new AppError(CODES.CORRUPT, 'hwp.invalid', {}, detail ? String(detail).slice(0, 100) : '');
}

/** CFB(Compound File Binary) 컨테이너에서 스트림 경로→바이트 맵을 읽는다. */
export function readCfbStreams(bytes) {
  if (!hasCfbSig(bytes)) throw cfbError('not-cfb');
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const major = dv.getUint16(26, true);
  const sectorShift = dv.getUint16(30, true);
  const miniShift = dv.getUint16(32, true);
  if (!((major === 3 && sectorShift === 9) || (major === 4 && sectorShift === 12))) throw cfbError('sector');
  if (miniShift !== 6) throw cfbError('mini');
  const sectorSize = 1 << sectorShift;
  const miniSize = 1 << miniShift;
  const perSector = sectorSize / 4;
  const numFatSectors = dv.getUint32(44, true);
  const firstDir = dv.getUint32(48, true);
  const miniCutoff = dv.getUint32(56, true);
  const firstMiniFat = dv.getUint32(60, true);
  const numMiniFat = dv.getUint32(64, true);
  const firstDifat = dv.getUint32(68, true);
  const numDifat = dv.getUint32(72, true);

  const sectorStart = (id) => (id + 1) * sectorSize;
  const sectorBytes = (id) => {
    const off = sectorStart(id);
    if (id >= 0xFFFFFFFA || off < 0 || off + sectorSize > bytes.length) throw cfbError('sector-range');
    return bytes.subarray(off, off + sectorSize);
  };
  const readChain = (start, limit = MAX_STREAM_SECTORS) => {
    const out = [];
    const seen = new Set();
    let id = start;
    while (id !== ENDOFCHAIN && id !== FREESECT) {
      if (id >= 0xFFFFFFFA) break;
      if (seen.has(id) || out.length > limit) throw cfbError('chain-loop');
      seen.add(id);
      out.push(id);
      if (id * 4 + 4 > fatByteLength()) throw cfbError('fat-range');
      id = fat[id];
    }
    return out;
  };
  // --- DIFAT (FAT 섹터 목록) ---
  const difat = [];
  for (let i = 0; i < 109; i++) {
    const v = dv.getUint32(76 + i * 4, true);
    if (v !== FREESECT) difat.push(v);
  }
  let dif = firstDifat;
  let guard = 0;
  const seenDif = new Set();
  while (dif !== ENDOFCHAIN && dif !== FREESECT && guard++ <= numDifat + 2) {
    if (seenDif.has(dif)) throw cfbError('difat-loop');
    seenDif.add(dif);
    const sec = sectorBytes(dif);
    const sdv = new DataView(sec.buffer, sec.byteOffset, sec.byteLength);
    for (let i = 0; i < perSector - 1; i++) {
      const v = sdv.getUint32(i * 4, true);
      if (v !== FREESECT) difat.push(v);
    }
    dif = sdv.getUint32((perSector - 1) * 4, true);
  }
  const fatSectors = difat.slice(0, numFatSectors);
  if (!fatSectors.length) throw cfbError('no-fat');
  const fat = new Uint32Array(fatSectors.length * perSector);
  fatSectors.forEach((sid, i) => {
    const sec = sectorBytes(sid);
    const sdv = new DataView(sec.buffer, sec.byteOffset, sec.byteLength);
    for (let k = 0; k < perSector; k++) fat[i * perSector + k] = sdv.getUint32(k * 4, true);
  });
  function fatByteLength() { return fat.length * 4; }

  // --- 디렉터리 ---
  const dirSectors = readChain(firstDir, 100000);
  if (!dirSectors.length) throw cfbError('no-dir');
  const dirBytes = new Uint8Array(dirSectors.length * sectorSize);
  dirSectors.forEach((sid, i) => dirBytes.set(sectorBytes(sid), i * sectorSize));
  const entries = [];
  for (let off = 0; off + 128 <= dirBytes.length; off += 128) {
    const nameLen = u16(dirBytes, off + 64);
    let name = '';
    const chars = Math.min(31, Math.max(0, Math.floor((nameLen || 2) / 2) - 1));
    for (let i = 0; i < chars; i++) {
      const c = u16(dirBytes, off + i * 2);
      if (c === 0) break;
      name += String.fromCharCode(c);
    }
    const type = dirBytes[off + 66];
    const left = u32(dirBytes, off + 68);
    const right = u32(dirBytes, off + 72);
    const child = u32(dirBytes, off + 76);
    const start = u32(dirBytes, off + 116);
    const low = u32(dirBytes, off + 120);
    const high = u32(dirBytes, off + 124);
    const size = high > 0x1FFFFF ? Infinity : low + high * 0x100000000;
    entries.push({ id: off / 128, name, type, left, right, child, start, size });
  }
  if (!entries.length || entries[0].type !== 5) throw cfbError('no-root');
  const streams = new Map();
  const seenDir = new Set();
  function walkSibling(id, prefix) {
    if (id >= entries.length || id >= 0xFFFFFFFA || seenDir.has(id)) return;
    const e = entries[id];
    if (!e || e.type === 0) return;
    seenDir.add(id);
    walkSibling(e.left, prefix);
    const path = prefix ? `${prefix}/${e.name}` : e.name;
    if (e.type === 2) {
      streams.set(path.toLowerCase(), e);
    } else if (e.type === 1 || e.type === 5) {
      walkSibling(e.child, e.type === 5 ? '' : path);
    }
    walkSibling(e.right, prefix);
  }
  walkSibling(entries[0].child, '');

  const normalStream = (start, size) => {
    if (!Number.isFinite(size) || size < 0 || size > MAX_STREAM_BYTES) throw cfbError('stream-size');
    if (size === 0) return new Uint8Array(0);
    const chain = readChain(start);
    if (chain.length * sectorSize < size) throw cfbError('stream-short');
    const out = new Uint8Array(size);
    let p = 0;
    for (const sid of chain) {
      if (p >= size) break;
      const sec = sectorBytes(sid);
      const n = Math.min(sectorSize, size - p);
      out.set(sec.subarray(0, n), p);
      p += n;
    }
    return out;
  };
  const root = entries[0];
  const rootData = normalStream(root.start, Number.isFinite(root.size) ? root.size : 0);
  let miniFat = null;
  if (numMiniFat > 0 && firstMiniFat !== ENDOFCHAIN && firstMiniFat !== FREESECT) {
    const mf = normalStream(firstMiniFat, numMiniFat * sectorSize);
    miniFat = new Uint32Array(Math.floor(mf.length / 4));
    const mdv = new DataView(mf.buffer, mf.byteOffset, mf.byteLength);
    for (let i = 0; i < miniFat.length; i++) miniFat[i] = mdv.getUint32(i * 4, true);
  }
  const readMiniChain = (start, size) => {
    if (!miniFat) throw cfbError('no-minifat');
    const out = new Uint8Array(size);
    let p = 0, id = start, seen = new Set();
    while (id !== ENDOFCHAIN && id !== FREESECT && p < size) {
      if (seen.has(id) || id >= miniFat.length || seen.size > MAX_STREAM_SECTORS) throw cfbError('mini-chain');
      seen.add(id);
      const off = id * miniSize;
      if (off + miniSize > rootData.length) throw cfbError('mini-range');
      const n = Math.min(miniSize, size - p);
      out.set(rootData.subarray(off, off + n), p);
      p += n;
      id = miniFat[id];
    }
    if (p < size) throw cfbError('mini-short');
    return out;
  };
  const result = new Map();
  for (const [key, e] of streams.entries()) {
    if (!Number.isFinite(e.size) || e.size > MAX_STREAM_BYTES) throw cfbError('stream-too-large');
    if (e.size === 0) result.set(key, new Uint8Array(0));
    else if (e.size < miniCutoff) result.set(key, readMiniChain(e.start, e.size));
    else result.set(key, normalStream(e.start, e.size));
  }
  return result;
}

/* ============================== HWP 레코드 ============================== */
const TAG_PARA_HEADER = 0x42;
const TAG_PARA_TEXT = 0x43;
const TAG_CTRL_HEADER = 0x47;
const TAG_LIST_HEADER = 0x48;
const TAG_TABLE = 0x4D;

function decompressHwp(data) {
  if (!data || data.length === 0) return new Uint8Array(0);
  let out = null;
  try {
    // 한글은 zlib 헤더 없는 raw Deflate(RFC 1951)를 사용 (표준 문서)
    out = inflateSync(data);
  } catch (e1) {
    try {
      // 일부 도구가 zlib 헤더를 붙여 저장한 경우를 위한 안전한 대체 경로
      out = unzlibSync(data);
    } catch (_) {
      throw cfbError('inflate:' + ((e1 && e1.message) || e1));
    }
  }
  if (!out || out.length > MAX_STREAM_BYTES) throw cfbError('inflate-size');
  return out;
}

function parseRecords(stream) {
  const recs = [];
  let p = 0;
  let guard = 0;
  while (p + 4 <= stream.length && guard++ < 2000000) {
    const hdr = u32(stream, p); p += 4;
    const tag = hdr & 0x3FF;
    const level = (hdr >>> 10) & 0x3FF;
    let size = (hdr >>> 20) & 0xFFF;
    if (size === 0xFFF) {
      if (p + 4 > stream.length) break;
      size = u32(stream, p); p += 4;
    }
    if (size > stream.length - p) break; // 잘린 레코드는 안전하게 중단
    recs.push({ tag, level, data: stream.subarray(p, p + size) });
    p += size;
  }
  return recs;
}

function buildTree(recs) {
  const root = { tag: -1, level: -1, data: new Uint8Array(0), children: [] };
  const stack = [root];
  for (const r of recs) {
    while (stack.length > 1 && stack[stack.length - 1].level >= r.level) stack.pop();
    const node = { tag: r.tag, level: r.level, data: r.data, children: [] };
    stack[stack.length - 1].children.push(node);
    stack.push(node);
  }
  return root;
}

/** HWPTAG_PARA_TEXT(UTF-16LE + 제어문자) → 사람이 읽는 문자열 */
export function decodeParaText(data, limitChars = Infinity) {
  const maxBytes = Math.min(data.length, Number.isFinite(limitChars) ? limitChars * 2 : data.length);
  let i = 0;
  let out = '';
  while (i + 1 < maxBytes) {
    const code = data[i] | (data[i + 1] << 8);
    if (code < 32) {
      if (code === 9) { out += '\t'; i += 16; continue; }          // 인라인 탭 (8 WCHAR)
      if (code === 10) { out += '\n'; i += 2; continue; }           // 줄 끝
      if (code === 13) break;                                      // 문단 끝
      if (code === 24) { out += '-'; i += 2; continue; }            // 하이픈
      if (code === 30 || code === 31) { out += ' '; i += 2; continue; } // 묶음/고정폭 빈칸
      if (code >= 1 && code <= 23) { i += 16; continue; }           // 확장/인라인 컨트롤 (8 WCHAR)
      i += 2; continue;
    }
    out += String.fromCharCode(code);
    i += 2;
  }
  return out;
}

function ctrlId(data) {
  if (!data || data.length < 4) return '';
  return String.fromCharCode(data[3], data[2], data[1], data[0]);
}

function paraTextOfNode(node) {
  if (!node) return '';
  const hdr = node.children ? null : null;
  let nChars = Infinity;
  for (const c of node.children || []) {
    if (c.tag !== TAG_PARA_TEXT) continue;
    if (nChars === Infinity && node.data && node.data.length >= 4) nChars = u32(node.data, 0) & 0x7FFFFFFF;
    return decodeParaText(c.data, nChars);
  }
  // PARA_TEXT가 자식이 아니라 바로 뒤 레코드인 비표준 파일은 여기서 처리하지 않음(안전)
  return '';
}

function collectParaTexts(node) {
  const out = [];
  function walk(n) {
    for (const c of n.children || []) {
      if (c.tag === TAG_PARA_HEADER) {
        const t = paraTextOfNode(c);
        if (t !== '') out.push(t);
        // 셀 안 중첩 표의 셀 문단은 중복 방지를 위해 여기서 더 내려가지 않음
      } else if (c.tag !== TAG_TABLE) {
        walk(c);
      }
    }
  }
  walk(node);
  return out;
}

function parseTableControl(ctrlNode) {
  const tableNode = (ctrlNode.children || []).find((c) => c.tag === TAG_TABLE);
  if (!tableNode || tableNode.data.length < 8) return null;
  let rowCount = u16(tableNode.data, 4);
  let colCount = u16(tableNode.data, 6);
  if (rowCount <= 0 || colCount <= 0 || rowCount > 200 || colCount > 100) return null;
  const children = ctrlNode.children || [];
  const tablePos = children.indexOf(tableNode);
  const cells = [];
  for (let i = 0; i < children.length; i++) {
    const ch = children[i];
    if (ch.tag !== TAG_LIST_HEADER) continue;
    if (i < tablePos) continue; // 표 앞의 캡션 리스트
    if (!ch.data || ch.data.length < 18) continue;
    const col = u16(ch.data, 8);
    const row = u16(ch.data, 10);
    const colSpan = Math.max(1, u16(ch.data, 12) || 1);
    const rowSpan = Math.max(1, u16(ch.data, 14) || 1);
    let paras = collectParaTexts(ch);
    if (!paras.length) {
      // 일부 파일은 셀 문단이 LIST_HEADER의 형제(같은 레벨)로 이어짐
      for (let j = i + 1; j < children.length; j++) {
        const nx = children[j];
        if (nx.tag === TAG_LIST_HEADER) break;
        if (nx.tag === TAG_PARA_HEADER) {
          const t = paraTextOfNode(nx);
          if (t !== '') paras.push(t);
        }
      }
    }
    cells.push({ row, col, rowSpan, colSpan, text: paras.join('\n').replace(/\n+$/g, '') });
  }
  if (!cells.length) return null;
  if (!rowCount || !colCount) {
    rowCount = Math.max(...cells.map((c) => c.row + c.rowSpan));
    colCount = Math.max(...cells.map((c) => c.col + c.colSpan));
  }
  const grid = Array.from({ length: rowCount }, () => Array.from({ length: colCount }, () => ''));
  const occupied = Array.from({ length: rowCount }, () => Array.from({ length: colCount }, () => false));
  for (const cell of cells) {
    if (cell.row < 0 || cell.col < 0 || cell.row >= rowCount || cell.col >= colCount) continue;
    grid[cell.row][cell.col] = cell.text;
    occupied[cell.row][cell.col] = true;
    // 병합 셀: 첫 칸에만 글자를 두고 나머지는 빈 칸으로 표시(정직한 단순화)
    for (let r = cell.row; r < Math.min(rowCount, cell.row + cell.rowSpan); r++) {
      for (let c = cell.col; c < Math.min(colCount, cell.col + cell.colSpan); c++) occupied[r][c] = true;
    }
  }
  const rows = grid.map((r) => r.slice());
  while (rows.length && rows[rows.length - 1].every((v) => v === '')) rows.pop();
  return rows.length ? rows : null;
}

function paragraphsFromPrvText(raw) {
  if (!raw || !raw.length) return [];
  let text = '';
  try {
    // PrvText는 BOM 없는 UTF-16LE인 경우가 많음
    if (raw.length >= 2 && raw[0] === 0xFF && raw[1] === 0xFE) {
      text = new TextDecoder('utf-16le').decode(raw.subarray(2));
    } else {
      text = new TextDecoder('utf-16le').decode(raw);
    }
  } catch (_) { return []; }
  text = text.replace(/^\uFEFF/, '').replace(/\u0000+$/g, '');
  const lines = text.split(/\r\n|\r|\n/).map((s) => s.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').trimEnd());
  return lines.filter((s) => s.trim() !== '').map((s) => ({ type: 'p', text: s }));
}

/**
 * HWP 5.0 문서 파싱
 * @returns {{blocks:Array, previewOnly:boolean, paragraphs:number, tables:number, images:Array, version:string, flags:object}}
 */
export function parseHwp(bytes) {
  const streams = readCfbStreams(bytes);
  const fh = streams.get('fileheader');
  if (!fh || fh.length < 40) throw cfbError('no-fileheader');
  const sig = new TextDecoder('latin1').decode(fh.subarray(0, 17));
  if (sig !== 'HWP Document File') throw cfbError('bad-signature');
  const versionRaw = u32(fh, 32);
  const major = (versionRaw >>> 24) & 0xFF;
  const minor = (versionRaw >>> 16) & 0xFF;
  const build = (versionRaw >>> 8) & 0xFF;
  const rev = versionRaw & 0xFF;
  const flagsRaw = u32(fh, 36);
  const encryptVersion = u32(fh, 44);
  // 비밀번호 보호(flags bit1)는 즉시 차단. EncryptVersion>0만 적혀 있는 파일은(도구가 쓴 값)
  // 실제로 풀리는지 먼저 시도하고, 풀리지 않을 때만 암호 보호로 안내한다.
  if (flagsRaw & 2 || (flagsRaw & 0x10)) throw new AppError(CODES.ENCRYPTED, 'hwp.encrypted');
  const suspectEncrypted = encryptVersion > 0;
  const compressed = !!(flagsRaw & 1);
  if ((flagsRaw & 4) && !Array.from(streams.keys()).some((k) => k.startsWith('bodytext/'))) {
    // 배포용 문서(DRM)는 본문이 암호화된 ViewText에만 있음
    throw new AppError(CODES.ENCRYPTED, 'hwp.encrypted');
  }
  const flags = { compressed, distribution: !!(flagsRaw & 4), version: `${major}.${minor}.${build}.${rev}` };

  const sections = Array.from(streams.keys())
    .filter((k) => /^bodytext\/section\d+$/.test(k))
    .sort((a, b) => parseInt(a.match(/(\d+)$/)[1], 10) - parseInt(b.match(/(\d+)$/)[1], 10));

  const blocks = [];
  let paragraphs = 0, tables = 0;
  for (const sec of sections) {
    let raw = streams.get(sec);
    if (compressed && raw.length) {
      try { raw = decompressHwp(raw); } catch (e) {
        if (suspectEncrypted) throw new AppError(CODES.ENCRYPTED, 'hwp.encrypted');
        throw e;
      }
    }
    const tree = buildTree(parseRecords(raw));
    for (const node of tree.children) {
      if (node.tag !== TAG_PARA_HEADER) continue;
      if (paragraphs >= HWP_MAX_PARAS) break;
      const text = paraTextOfNode(node);
      if (text.trim() !== '') {
        blocks.push({ type: 'p', text });
        paragraphs++;
      }
      // 표 컨트롤(문단의 자식 CTRL_HEADER 'tbl ')
      for (const c of node.children || []) {
        if (c.tag !== TAG_CTRL_HEADER) continue;
        if (ctrlId(c.data) !== 'tbl ') continue;
        const rows = parseTableControl(c);
        if (rows) { blocks.push({ type: 'table', rows }); tables++; }
      }
    }
  }

  let previewOnly = false;
  if (!blocks.length) {
    const prv = streams.get('prvtext');
    if (prv && prv.length) {
      const fallback = paragraphsFromPrvText(prv);
      if (fallback.length) {
        blocks.push(...fallback);
        paragraphs = fallback.length;
        previewOnly = true;
      }
    }
  }
  const images = [];
  return { blocks, previewOnly, paragraphs, tables, images, version: flags.version, flags };
}

export const __hwpInternals = { parseRecords, buildTree, decodeParaText, ctrlId, readCfbStreams };
