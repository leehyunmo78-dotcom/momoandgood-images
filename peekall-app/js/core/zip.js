// 바로뷰(PeekAll) — ZIP 목록 보기 · 안전 미리보기 (100% 로컬)
// Zip-Bomb 방어: 중앙 디렉터리의 '선언된 크기'로 압축을 풀기 전에 한도를 검사합니다.
// 한도: 항목 5,000개 · 항목당 100MB · 전체 500MB · 압축비 100:1(1MB 이상 항목)
import { inflateSync } from '../../vendor/fflate/fflate.esm.js';
import { LIMITS } from './limits.js';
import { AppError, CODES } from './errors.js';
import { extOf } from './dom.js';
import { IMAGE_EXTS, TEXT_EXT_KIND } from './filetype.js';

/* ---------- CRC-32 ---------- */
let CRC_TABLE = null;
function crcTable() {
  if (CRC_TABLE) return CRC_TABLE;
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1;
    t[n] = c >>> 0;
  }
  CRC_TABLE = t;
  return t;
}
export function crc32(bytes) {
  const t = crcTable();
  let c = 0xFFFFFFFF;
  for (let i = 0; i < bytes.length; i++) c = t[(c ^ bytes[i]) & 0xFF] ^ (c >>> 8);
  return (c ^ 0xFFFFFFFF) >>> 0;
}

function decodeZipName(nameBytes, flags) {
  if (flags & 0x800) return new TextDecoder('utf-8').decode(nameBytes);
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(nameBytes);
  } catch (_) {
    try {
      return new TextDecoder('euc-kr').decode(nameBytes);
    } catch (__) {
      return new TextDecoder('iso-8859-1').decode(nameBytes);
    }
  }
}

function dosDateTime(date, time) {
  try {
    const year = 1980 + ((date >> 9) & 0x7F);
    const month = (date >> 5) & 0x0F;
    const day = date & 0x1F;
    const hours = (time >> 11) & 0x1F;
    const minutes = (time >> 5) & 0x3F;
    const seconds = (time & 0x1F) * 2;
    if (month < 1 || month > 12 || day < 1) return null;
    return new Date(year, month - 1, day, hours, minutes, seconds);
  } catch (_) {
    return null;
  }
}

function hasZip64Extra(extra, dv, start) {
  let p = start;
  const end = start + extra.length;
  while (p + 4 <= end) {
    const id = dv.getUint16(p, true);
    const size = dv.getUint16(p + 2, true);
    if (id === 0x0001) return true;
    p += 4 + size;
  }
  return false;
}

/**
 * ZIP 중앙 디렉터리 파싱 + Zip-Bomb 한도 검사 (압축 해제 전)
 * @param {Uint8Array} bytes
 * @returns {{entries:Array, totalUncompressed:number}}
 */
export function parseZipDirectory(bytes) {
  if (!bytes || bytes.length < 22) throw new AppError(CODES.CORRUPT, 'zip.notZip');
  let eocd = -1;
  const minScan = Math.max(0, bytes.length - 65557);
  for (let i = bytes.length - 22; i >= minScan; i--) {
    if (bytes[i] === 0x50 && bytes[i + 1] === 0x4B && bytes[i + 2] === 0x05 && bytes[i + 3] === 0x06) { eocd = i; break; }
  }
  if (eocd < 0) throw new AppError(CODES.CORRUPT, 'zip.notZip');

  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const diskNo = dv.getUint16(eocd + 4, true);
  const cdDisk = dv.getUint16(eocd + 6, true);
  const diskEntries = dv.getUint16(eocd + 8, true);
  const totalEntries = dv.getUint16(eocd + 10, true);
  const cdSize = dv.getUint32(eocd + 12, true);
  const cdOffset = dv.getUint32(eocd + 16, true);

  if (diskNo !== 0 || cdDisk !== 0 || diskEntries !== totalEntries) {
    throw new AppError(CODES.CORRUPT, 'zip.multiDisk');
  }
  if (totalEntries === 0xFFFF || cdOffset === 0xFFFFFFFF || cdSize === 0xFFFFFFFF) {
    throw new AppError(CODES.CORRUPT, 'zip.zip64');
  }
  if (totalEntries > LIMITS.ZIP_MAX_ENTRIES) {
    throw new AppError(CODES.ZIPBOMB, 'err.DVE-102', { reason: 'entries' });
  }
  if (cdOffset + cdSize > bytes.length) throw new AppError(CODES.CORRUPT, 'zip.badDir');

  const entries = [];
  let p = cdOffset;
  let totalUncomp = 0;
  for (let idx = 0; idx < totalEntries; idx++) {
    if (p + 46 > bytes.length || dv.getUint32(p, true) !== 0x02014B50) {
      throw new AppError(CODES.CORRUPT, 'zip.badDir');
    }
    const flags = dv.getUint16(p + 8, true);
    const method = dv.getUint16(p + 10, true);
    const modTime = dv.getUint16(p + 12, true);
    const modDate = dv.getUint16(p + 14, true);
    const crc = dv.getUint32(p + 16, true);
    const compSize = dv.getUint32(p + 20, true);
    const uncompSize = dv.getUint32(p + 24, true);
    const nameLen = dv.getUint16(p + 28, true);
    const extraLen = dv.getUint16(p + 30, true);
    const commentLen = dv.getUint16(p + 32, true);
    const localOffset = dv.getUint32(p + 42, true);

    if (p + 46 + nameLen + extraLen + commentLen > bytes.length) throw new AppError(CODES.CORRUPT, 'zip.badDir');
    const nameBytes = bytes.subarray(p + 46, p + 46 + nameLen);
    const extra = bytes.subarray(p + 46 + nameLen, p + 46 + nameLen + extraLen);

    if (compSize === 0xFFFFFFFF || uncompSize === 0xFFFFFFFF || localOffset === 0xFFFFFFFF || hasZip64Extra(extra, dv, p + 46 + nameLen)) {
      throw new AppError(CODES.CORRUPT, 'zip.zip64');
    }

    const name = decodeZipName(nameBytes, flags);
    const isDir = name.endsWith('/');
    const entry = {
      idx,
      name,
      flags,
      encrypted: (flags & 1) === 1,
      method,
      compSize,
      uncompSize,
      crc,
      modDate,
      modTime,
      date: dosDateTime(modDate, modTime),
      localOffset,
      isDir,
      unsupported: !isDir && method !== 0 && method !== 8,
    };

    // --- 선언 크기 기준 Zip-Bomb 검사 ---
    if (!isDir) {
      if (uncompSize > LIMITS.ZIP_MAX_ENTRY_BYTES) {
        throw new AppError(CODES.ZIPBOMB, 'err.DVE-102', { reason: 'entry-size', name: name.slice(0, 60) });
      }
      totalUncomp += uncompSize;
      if (totalUncomp > LIMITS.ZIP_MAX_TOTAL_BYTES) {
        throw new AppError(CODES.ZIPBOMB, 'err.DVE-102', { reason: 'total-size' });
      }
      if (uncompSize > LIMITS.ZIP_RATIO_MIN_BYTES) {
        const ratio = compSize > 0 ? uncompSize / compSize : Infinity;
        if (ratio > LIMITS.ZIP_MAX_RATIO) {
          throw new AppError(CODES.ZIPBOMB, 'err.DVE-102', { reason: 'ratio', name: name.slice(0, 60) });
        }
      }
    }
    entries.push(entry);
    p += 46 + nameLen + extraLen + commentLen;
  }
  return { entries, totalUncompressed: totalUncomp };
}

/**
 * 항목 하나만 압축 해제 (한도 재검증 + CRC 검증)
 * @returns {Uint8Array}
 */
export function extractEntry(bytes, entry) {
  if (entry.encrypted) throw new AppError(CODES.ENCRYPTED, 'zip.encryptedEntry');
  if (entry.isDir) return new Uint8Array(0);
  if (entry.unsupported) throw new AppError(CODES.CORRUPT, 'zip.unsupportedMethod');
  if (entry.uncompSize > LIMITS.ZIP_MAX_ENTRY_BYTES) throw new AppError(CODES.ZIPBOMB, 'err.DVE-102', { reason: 'entry-size' });

  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const off = entry.localOffset;
  if (off + 30 > bytes.length || dv.getUint32(off, true) !== 0x04034B50) throw new AppError(CODES.CORRUPT, 'zip.badLocal');
  const nameLen = dv.getUint16(off + 26, true);
  const extraLen = dv.getUint16(off + 28, true);
  const dataStart = off + 30 + nameLen + extraLen;
  if (dataStart + entry.compSize > bytes.length) throw new AppError(CODES.CORRUPT, 'zip.badLocal');
  const slice = bytes.subarray(dataStart, dataStart + entry.compSize);

  let out;
  if (entry.method === 0) {
    out = slice.slice();
  } else {
    try {
      out = inflateSync(slice, { out: new Uint8Array(entry.uncompSize) });
    } catch (e) {
      throw new AppError(CODES.CORRUPT, 'zip.inflateFail', {}, String((e && e.message) || e).slice(0, 120));
    }
  }
  if (out.length < entry.uncompSize || out.length > entry.uncompSize) {
    throw new AppError(CODES.CORRUPT, 'zip.sizeMismatch');
  }
  if (crc32(out) !== entry.crc) throw new AppError(CODES.CORRUPT, 'zip.crc');
  return out;
}

/** ZIP 항목의 미리보기 종류 판정 */
export function zipEntryViewKind(name) {
  const ext = extOf(name);
  if (ext === 'zip') return 'nested-zip';
  if (TEXT_EXT_KIND[ext]) return 'text';
  if (IMAGE_EXTS.includes(ext)) return 'image';
  return 'other';
}

/** ratio 계산(표시용) */
export function zipRatio(entry) {
  if (!entry || entry.uncompSize === 0) return 0;
  if (entry.compSize === 0) return Infinity;
  return entry.uncompSize / entry.compSize;
}
