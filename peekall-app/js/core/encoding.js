// 바로뷰(PeekAll) — 인코딩 자동 감지 · 디코딩 · 원래 인코딩 유지 인코딩
// 브라우저 내장 TextDecoder 사용 (외부 라이브러리 없음). UTF-8 외 인코딩 '쓰기'는 enc_tables.js의 사실 데이터 테이블 사용.
import { encodeCp949, encodeSjis } from './enc_tables.js';

export const ENCODINGS = Object.freeze([
  { id: 'utf-8', label: 'UTF-8', short: 'UTF-8' },
  { id: 'euc-kr', label: 'EUC-KR / CP949', short: 'EUC-KR' },
  { id: 'shift_jis', label: 'Shift-JIS (CP932)', short: 'Shift-JIS' },
  { id: 'iso-8859-1', label: 'ISO-8859-1', short: 'Latin-1' },
  { id: 'utf-16le', label: 'UTF-16LE', short: 'UTF-16LE' },
  { id: 'utf-16be', label: 'UTF-16BE', short: 'UTF-16BE' },
]);

export function isSupportedEncoding(id) {
  return ENCODINGS.some((e) => e.id === id);
}

function hasPrefix(bytes, arr, offset = 0) {
  if (bytes.length < offset + arr.length) return false;
  for (let i = 0; i < arr.length; i++) if (bytes[offset + i] !== arr[i]) return false;
  return true;
}

/** BOM 감지 → { textBom: 'utf-8'|'utf-16le'|'utf-16be'|null } */
export function detectBom(bytes) {
  if (hasPrefix(bytes, [0xEF, 0xBB, 0xBF])) return 'utf-8';
  if (hasPrefix(bytes, [0xFF, 0xFE])) return 'utf-16le';
  if (hasPrefix(bytes, [0xFE, 0xFF])) return 'utf-16be';
  return null;
}

function tryDecodeFatal(bytes, enc) {
  try {
    return new TextDecoder(enc, { fatal: true }).decode(bytes);
  } catch (_) {
    return null;
  }
}

function stats(text) {
  let hangul = 0;
  let kana = 0;
  let cjk = 0;
  let latin1High = 0;
  let ctrl = 0;
  let printable = 0;
  const len = Math.min(text.length, 200000);
  for (let i = 0; i < len; i++) {
    const c = text.charCodeAt(i);
    if (c >= 0xAC00 && c <= 0xD7A3) hangul++;
    else if ((c >= 0x3040 && c <= 0x30FF) || (c >= 0xFF66 && c <= 0xFF9F)) kana++;
    else if (c >= 0x4E00 && c <= 0x9FFF) cjk++;
    else if (c >= 0x80 && c <= 0xFF) latin1High++;
    else if (c < 0x20 && c !== 0x09 && c !== 0x0A && c !== 0x0D) ctrl++;
    if (c >= 0x20 || c === 0x09 || c === 0x0A || c === 0x0D) printable++;
  }
  return { hangul, kana, cjk, latin1High, ctrl, printable, len };
}

function hasControlGarbage(bytes) {
  const n = Math.min(bytes.length, 8192);
  let nul = 0;
  for (let i = 0; i < n; i++) if (bytes[i] === 0) nul++;
  return nul > Math.max(1, n * 0.02);
}

/**
 * 인코딩 자동 감지
 * @returns {{encoding:string, confidence:'high'|'medium'|'low', bom:string|null, reason:string}}
 */
export function detectEncoding(bytes) {
  const bom = detectBom(bytes);
  if (bom) return { encoding: bom, confidence: 'high', bom, reason: 'bom' };
  if (!bytes || bytes.length === 0) return { encoding: 'utf-8', confidence: 'high', bom: null, reason: 'empty' };

  let ascii = true;
  const n = Math.min(bytes.length, 65536);
  for (let i = 0; i < n; i++) {
    if (bytes[i] >= 0x80) { ascii = false; break; }
  }
  if (ascii) return { encoding: 'utf-8', confidence: 'high', bom: null, reason: 'ascii' };

  // 1) 엄격한 UTF-8
  const utf8 = tryDecodeFatal(bytes, 'utf-8');
  if (utf8 != null) {
    // UTF-8로 읽히면 대부분 UTF-8. 다만 제어문자가 과도하면 의심.
    const st = stats(utf8);
    if (st.ctrl === 0) return { encoding: 'utf-8', confidence: 'high', bom: null, reason: 'utf8-strict' };
  }

  // 2) EUC-KR(CP949) · Shift-JIS 엄격 디코딩 점수 비교
  const candidates = [];
  const euckr = tryDecodeFatal(bytes, 'euc-kr');
  if (euckr != null) {
    const st = stats(euckr);
    const score = st.hangul * 4 + st.cjk * 1.5 - st.ctrl * 20;
    candidates.push({ encoding: 'euc-kr', score, st });
  }
  const sjis = tryDecodeFatal(bytes, 'shift_jis');
  if (sjis != null) {
    const st = stats(sjis);
    const score = st.kana * 4 + st.cjk * 1.5 + st.hangul * 0.5 - st.ctrl * 20;
    candidates.push({ encoding: 'shift_jis', score, st });
  }
  if (candidates.length) {
    candidates.sort((a, b) => b.score - a.score);
    const best = candidates[0];
    if (best.score >= 4) {
      return {
        encoding: best.encoding,
        confidence: best.score >= 16 ? 'high' : 'medium',
        bom: null,
        reason: best.encoding === 'euc-kr' ? 'korean-bytes' : 'japanese-bytes',
      };
    }
  }

  // 2.5) 서유럽(Latin-1) 텍스트 가능성: C1 제어영역(0x80-0x9F)이 거의 없고,
  //      라틴 확장 문자가 들어 있으며, 제어문자가 적으면 ISO-8859-1로 본다.
  {
    let suspicious = 0;
    let hi = 0;
    let letters = 0;
    let ctrl = 0;
    const n2 = Math.min(bytes.length, 65536);
    for (let k = 0; k < n2; k++) {
      const b = bytes[k];
      if (b >= 0x80 && b <= 0x9F) suspicious++;
      else if (b >= 0xA0) hi++;
      else if ((b >= 0x41 && b <= 0x5A) || (b >= 0x61 && b <= 0x7A)) letters++;
      else if (b < 0x20 && b !== 0x09 && b !== 0x0A && b !== 0x0D && b !== 0x0C) ctrl++;
    }
    if (hi > 0 && ctrl === 0 && suspicious / Math.max(1, n2) < 0.02 && letters > 0) {
      return { encoding: 'iso-8859-1', confidence: 'low', bom: null, reason: 'latin1-plausible' };
    }
  }

  // 3) 비엄격 디코딩: U+FFFD가 가장 적은 후보 선택
  const lenient = [];
  for (const enc of ['utf-8', 'euc-kr', 'shift_jis']) {
    const text = new TextDecoder(enc, { fatal: false }).decode(bytes);
    let bad = 0;
    for (let i = 0; i < text.length; i++) if (text.charCodeAt(i) === 0xFFFD) bad++;
    lenient.push({ encoding: enc, bad });
  }
  lenient.sort((a, b) => a.bad - b.bad);
  if (lenient[0].bad === 0 || lenient[0].bad < lenient[1].bad) {
    return { encoding: lenient[0].encoding, confidence: lenient[0].bad === 0 ? 'medium' : 'low', bom: null, reason: 'lenient' };
  }

  // 4) 마지막: ISO-8859-1 (어떤 바이트도 디코딩 실패 없음)
  if (hasControlGarbage(bytes)) {
    return { encoding: 'iso-8859-1', confidence: 'low', bom: null, reason: 'binary-ish' };
  }
  return { encoding: 'iso-8859-1', confidence: 'low', bom: null, reason: 'latin1-fallback' };
}

/**
 * 바이트 → 텍스트
 * @returns {{text:string, replacements:number, ok:boolean}}
 */
export function decodeBytes(bytes, encoding) {
  let enc = encoding || 'utf-8';
  let input = bytes;
  const bom = detectBom(bytes);
  if (bom) {
    const bomLen = bom === 'utf-8' ? 3 : 2;
    // BOM이 알려 주는 인코딩과 요청 인코딩이 다르면 사용자 선택을 존중하되, 같은 인코딩이면 BOM 제거
    if (bom === enc) input = bytes.subarray(bomLen);
    if (bom === 'utf-8' && enc === 'utf-8') input = bytes.subarray(3);
  }
  const decoder = new TextDecoder(enc, { fatal: false });
  const text = decoder.decode(input);
  let replacements = 0;
  for (let i = 0; i < text.length; i++) if (text.charCodeAt(i) === 0xFFFD) replacements++;
  return { text, replacements, ok: replacements === 0 };
}

/**
 * 글자가 깨져 보이는지 추측 (모지바케 휴리스틱)
 * - U+FFFD(대체 문자)가 있으면 의심
 * - 라틴 확장 문자(Ã, Â, ì, ê …)가 비정상적으로 많으면 의심
 * - '?'가 많은데 글자 수가 충분히 길면 의심
 */
export function looksLikeMojibake(text) {
  if (!text) return false;
  const n = Math.min(text.length, 20000);
  let bad = 0;
  let latinish = 0;
  let asciiLetters = 0;
  let qmark = 0;
  let hangul = 0;
  let kana = 0;
  let cjk = 0;
  for (let i = 0; i < n; i++) {
    const c = text.charCodeAt(i);
    if (c === 0xFFFD) bad++;
    else if (c >= 0xAC00 && c <= 0xD7A3) hangul++;
    else if ((c >= 0x3040 && c <= 0x30FF) || (c >= 0xFF66 && c <= 0xFF9F)) kana++;
    else if (c >= 0x4E00 && c <= 0x9FFF) cjk++;
    else if ((c >= 0x80 && c <= 0x24F) || (c >= 0x2000 && c <= 0x27BF)) latinish++;
    else if ((c >= 0x41 && c <= 0x5A) || (c >= 0x61 && c <= 0x7A)) asciiLetters++;
    else if (c === 0x3F) qmark++;
  }
  if (bad > 0) return true;
  // 한글·가나·한자 문자가 없는데 라틴 확장·기호 문자가 알파벳보다 많으면 모지바케 가능성
  if (hangul === 0 && kana === 0 && cjk === 0) {
    if (latinish >= 4 && latinish / Math.max(1, latinish + asciiLetters) > 0.45) return true;
    if (qmark >= 6 && qmark / n > 0.04) return true;
  }
  return false;
}

/** cp1252(ISO-8859-1로 디코딩된 브라우저 기본) 역매핑 */
const CP1252_REV = new Map([
  [0x20AC, 0x80], [0x201A, 0x82], [0x0192, 0x83], [0x201E, 0x84], [0x2026, 0x85], [0x2020, 0x86], [0x2021, 0x87],
  [0x02C6, 0x88], [0x2030, 0x89], [0x0160, 0x8A], [0x2039, 0x8B], [0x0152, 0x8C], [0x017D, 0x8E],
  [0x2018, 0x91], [0x2019, 0x92], [0x201C, 0x93], [0x201D, 0x94], [0x2022, 0x95], [0x2013, 0x96], [0x2014, 0x97],
  [0x02DC, 0x98], [0x2122, 0x99], [0x0161, 0x9A], [0x203A, 0x9B], [0x0153, 0x9C], [0x017E, 0x9E], [0x0178, 0x9F],
]);

/**
 * 텍스트 → 바이트 (원래 인코딩 유지용)
 * @returns {{bytes:Uint8Array, unknownCount:number}}
 */
export function encodeText(text, encoding, opts = {}) {
  const enc = encoding || 'utf-8';
  const str = String(text == null ? '' : text);

  if (enc === 'utf-8') {
    const body = new TextEncoder().encode(str);
    if (opts.bom) {
      const out = new Uint8Array(body.length + 3);
      out[0] = 0xEF; out[1] = 0xBB; out[2] = 0xBF;
      out.set(body, 3);
      return { bytes: out, unknownCount: 0 };
    }
    return { bytes: body, unknownCount: 0 };
  }

  if (enc === 'utf-16le' || enc === 'utf-16be') {
    const out = new Uint8Array(str.length * 2 + 2);
    const le = enc === 'utf-16le';
    out[0] = le ? 0xFF : 0xFE;
    out[1] = le ? 0xFE : 0xFF;
    let p = 2;
    for (let i = 0; i < str.length; i++) {
      const c = str.charCodeAt(i);
      if (le) { out[p++] = c & 0xFF; out[p++] = c >> 8; }
      else { out[p++] = c >> 8; out[p++] = c & 0xFF; }
    }
    return { bytes: out, unknownCount: 0 };
  }

  if (enc === 'iso-8859-1') {
    const out = new Uint8Array(str.length);
    let unknown = 0;
    for (let i = 0; i < str.length; i++) {
      const c = str.charCodeAt(i);
      if (c <= 0xFF) out[i] = c;
      else if (CP1252_REV.has(c)) out[i] = CP1252_REV.get(c);
      else { out[i] = 0x3F; unknown++; }
    }
    return { bytes: out, unknownCount: unknown };
  }

  if (enc === 'euc-kr') {
    const r = encodeCp949(str);
    return { bytes: Uint8Array.from(r.bytes), unknownCount: r.unmappable };
  }

  if (enc === 'shift_jis') {
    const r = encodeSjis(str);
    return { bytes: Uint8Array.from(r.bytes), unknownCount: r.unmappable };
  }

  // 알 수 없는 인코딩 → UTF-8로 안전 저장
  return { bytes: new TextEncoder().encode(str), unknownCount: 0 };
}

/** encoding id → TextDecoder label */
export function decoderLabel(id) {
  switch (id) {
    case 'utf-8': return 'utf-8';
    case 'euc-kr': return 'euc-kr';
    case 'shift_jis': return 'shift_jis';
    case 'iso-8859-1': return 'iso-8859-1';
    case 'utf-16le': return 'utf-16le';
    case 'utf-16be': return 'utf-16be';
    default: return 'utf-8';
  }
}
