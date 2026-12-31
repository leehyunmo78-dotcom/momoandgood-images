// 바로뷰(PeekAll) — 이미지 헤더에서 해상도 읽기 (디코딩 전 50MP 한도 검사용) + SVG 활성 코드 검사

function u16be(b, i) { return (b[i] << 8) | b[i + 1]; }
function u32be(b, i) { return ((b[i] << 24) >>> 0) + (b[i + 1] << 16) + (b[i + 2] << 8) + b[i + 3]; }
function u16le(b, i) { return b[i] | (b[i + 1] << 8); }
function u32le(b, i) { return (b[i] | (b[i + 1] << 8) | (b[i + 2] << 16) | (b[i + 3] << 24)) >>> 0; }

/**
 * 이미지 헤더에서 {width, height} 추출 (실패 시 null)
 * @param {Uint8Array} bytes
 * @param {string} subtype png|jpeg|gif|webp|bmp|svg
 */
export function readImageSize(bytes, subtype) {
  try {
    const b = bytes;
    if (subtype === 'png') {
      if (b.length < 24) return null;
      return { width: u32be(b, 16), height: u32be(b, 20) };
    }
    if (subtype === 'gif') {
      if (b.length < 10) return null;
      return { width: u16le(b, 6), height: u16le(b, 8) };
    }
    if (subtype === 'bmp') {
      if (b.length < 26) return null;
      const w = Math.abs(u32le(b, 18) | 0);
      const h = Math.abs(u32le(b, 22) | 0);
      return { width: w, height: h };
    }
    if (subtype === 'webp') {
      if (b.length < 30) return null;
      const fourcc = String.fromCharCode(b[12], b[13], b[14], b[15]);
      if (fourcc === 'VP8 ') {
        return { width: u16le(b, 26) & 0x3FFF, height: u16le(b, 28) & 0x3FFF };
      }
      if (fourcc === 'VP8L') {
        const v = u32le(b, 21);
        return { width: (v & 0x3FFF) + 1, height: ((v >> 14) & 0x3FFF) + 1 };
      }
      if (fourcc === 'VP8X') {
        const w = 1 + (b[24] | (b[25] << 8) | (b[26] << 16));
        const h = 1 + (b[27] | (b[28] << 8) | (b[29] << 16));
        return { width: w, height: h };
      }
      return null;
    }
    if (subtype === 'jpeg') {
      let i = 2;
      const n = b.length;
      while (i + 9 < n) {
        if (b[i] !== 0xFF) { i++; continue; }
        let marker = b[i + 1];
        while (marker === 0xFF && i + 2 < n) { i++; marker = b[i + 1]; }
        if (marker === 0xD8 || marker === 0x01 || (marker >= 0xD0 && marker <= 0xD7)) { i += 2; continue; }
        if (marker === 0xD9 || marker === 0xDA) break;
        if (i + 4 > n) break;
        const segLen = u16be(b, i + 2);
        if (segLen < 2) break;
        const isSof = (marker >= 0xC0 && marker <= 0xCF) && marker !== 0xC4 && marker !== 0xC8 && marker !== 0xCC;
        if (isSof) {
          const h = u16be(b, i + 5);
          const w = u16be(b, i + 7);
          return { width: w, height: h };
        }
        i += 2 + segLen;
      }
      return null;
    }
    return null;
  } catch (_) {
    return null;
  }
}

/** SVG 텍스트에서 크기 추정 (width/height 또는 viewBox) */
export function readSvgSize(text) {
  try {
    const s = String(text || '');
    const tag = s.match(/<svg[^>]*>/i);
    if (!tag) return null;
    const t = tag[0];
    const wm = t.match(/\bwidth\s*=\s*["']\s*([\d.]+)\s*(px)?\s*["']/i);
    const hm = t.match(/\bheight\s*=\s*["']\s*([\d.]+)\s*(px)?\s*["']/i);
    if (wm && hm) return { width: Math.round(parseFloat(wm[1])), height: Math.round(parseFloat(hm[1])) };
    const vb = t.match(/\bviewBox\s*=\s*["']\s*[-\d.]+\s+[-\d.]+\s+([\d.]+)\s+([\d.]+)\s*["']/i);
    if (vb) return { width: Math.round(parseFloat(vb[1])), height: Math.round(parseFloat(vb[2])) };
    return null;
  } catch (_) {
    return null;
  }
}

/** SVG에 스크립트/이벤트/외부 참조가 들어 있는지 (실행은 <img> 모드라 절대 안 됨 — 배지 표시용) */
export function inspectSvg(text) {
  const s = String(text || '');
  const scripts = (s.match(/<script\b/gi) || []).length;
  const events = (s.match(/\son[a-z]+\s*=/gi) || []).length;
  const foreign = (s.match(/<foreignObject\b/gi) || []).length;
  const extRefs = (s.match(/(?:href|xlink:href)\s*=\s*["']\s*(?:https?:|javascript:|data:text\/html)/gi) || []).length;
  return { scripts, events, foreign, extRefs, active: scripts + events + foreign + extRefs > 0 };
}
