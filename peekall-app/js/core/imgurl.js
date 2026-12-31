// 바로뷰(PeekAll) — 내장 이미지(data: · blob:) 안전 판별 · 복원 (v3.5.1)
// ─────────────────────────────────────────────────────────────────────────────
// v3.5.0 실기기 버그(이현모님 이력서.docx 증명사진 → [이미지 차단]):
//   docx-preview 는 내장 그림을 Blob → FileReader.readAsDataURL 로 <img src="data:..."> 로 만든다.
//   그런데 [Content_Types].xml 의 확장자(Default Extension)와 word/media 파일 확장자가 어긋나면
//   contentTypes 조회가 실패해 type 없는 Blob 이 되고 → "data:application/octet-stream;base64,..."
//   로 나온다. 일부 문서 생성기는 "image/pjpeg" · "image/x-png" · "image/x-ms-bmp" 같은 별칭 MIME 을 쓴다.
//   v3.5.0 화이트리스트( png|jpe?g|gif|webp|bmp + ;base64 )는 두 경우를 모두 막아 [이미지 차단]이 됐다.
//
//   해결: ① 같은 출처 blob: URL 허용(앱이 스스로 만든 로컬 URL만)
//         ② data:image 별칭 MIME 허용 + 표준 MIME 으로 정규화(image/pjpeg → image/jpeg 등)
//         ③ MIME 이 없거나 application/octet-stream 이면 base64 본문의 매직 바이트로 실제 형식을 판별해 복원
//         ④ 외부 URL(http/https/protocol-relative/ftp/file/javascript)·data:image/svg+xml·알 수 없는 데이터는 계속 100% 차단
// ─────────────────────────────────────────────────────────────────────────────

/** 허용하는 래스터 이미지 표준 MIME (SVG 는 계속 차단) */
export const SAFE_RASTER_MIMES = Object.freeze(['image/png', 'image/jpeg', 'image/gif', 'image/webp', 'image/bmp']);

/** 별칭 MIME → 표준 MIME */
const MIME_ALIASES = Object.freeze({
  'image/jpg': 'image/jpeg',
  'image/jpe': 'image/jpeg',
  'image/pjpeg': 'image/jpeg',
  'image/jfif': 'image/jpeg',
  'image/x-png': 'image/png',
  'image/x-ms-bmp': 'image/bmp',
  'image/x-bmp': 'image/bmp',
  'image/x-win-bitmap': 'image/bmp',
});

function toBytes(input) {
  if (!input) return null;
  if (input instanceof Uint8Array) return input;
  if (typeof ArrayBuffer !== 'undefined' && input instanceof ArrayBuffer) return new Uint8Array(input);
  if (ArrayBuffer.isView && ArrayBuffer.isView(input)) return new Uint8Array(input.buffer, input.byteOffset, input.byteLength);
  return null;
}

/**
 * 매직 바이트로 실제 래스터 이미지 형식 판별 (FF D8 FF=JPEG · 89 50 4E 47=PNG · GIF · RIFF/WEBP · BM=BMP)
 * @returns {string} 표준 MIME 또는 '' (알 수 없음)
 */
export function sniffRasterMimeFromBytes(input) {
  const b = toBytes(input);
  if (!b || b.length < 3) return '';
  // JPEG: FF D8 FF
  if (b[0] === 0xFF && b[1] === 0xD8 && b[2] === 0xFF) return 'image/jpeg';
  // PNG: 89 50 4E 47 0D 0A 1A 0A
  if (b.length >= 8 && b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4E && b[3] === 0x47 &&
      b[4] === 0x0D && b[5] === 0x0A && b[6] === 0x1A && b[7] === 0x0A) return 'image/png';
  // GIF: GIF87a / GIF89a
  if (b.length >= 6 && b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46 && b[3] === 0x38 &&
      (b[4] === 0x37 || b[4] === 0x39) && b[5] === 0x61) return 'image/gif';
  // WEBP: RIFF....WEBP
  if (b.length >= 12 && b[0] === 0x52 && b[1] === 0x49 && b[2] === 0x46 && b[3] === 0x46 &&
      b[8] === 0x57 && b[9] === 0x45 && b[10] === 0x42 && b[11] === 0x50) return 'image/webp';
  // BMP: 'BM' + 예약 4바이트 0 + DIB 헤더 크기(12/40/52/56/108/124)
  if (b.length >= 18 && b[0] === 0x42 && b[1] === 0x4D &&
      b[6] === 0 && b[7] === 0 && b[8] === 0 && b[9] === 0) {
    const dib = b[14] | (b[15] << 8) | (b[16] << 16) | (b[17] << 24);
    if (dib === 12 || dib === 40 || dib === 52 || dib === 56 || dib === 108 || dib === 124) return 'image/bmp';
  }
  return '';
}

/**
 * base64 본문(또는 data: URL 전체)의 앞부분만 디코드해 매직 바이트로 형식 판별
 * @returns {string} 표준 MIME 또는 ''
 */
export function sniffRasterMimeFromBase64(input) {
  let s = String(input == null ? '' : input).trim();
  const comma = s.indexOf(',');
  if (/^data:/i.test(s) && comma > 0) s = s.slice(comma + 1);
  s = s.replace(/\s+/g, '');
  // 매직 바이트 판별에 필요한 앞 24바이트면 충분 (base64 32글자)
  const head = s.slice(0, 32);
  const cut = head.slice(0, Math.floor(head.length / 4) * 4);
  if (cut.length < 4) return '';
  let bin = '';
  try { bin = atob(cut); } catch (_) { return ''; }
  if (!bin) return '';
  const arr = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) arr[i] = bin.charCodeAt(i) & 0xFF;
  return sniffRasterMimeFromBytes(arr);
}

/** MIME 문자열을 허용 표준 MIME 으로 정규화 (별칭 포함). 허용 목록 밖이면 '' */
export function canonicalRasterMime(mime) {
  const m = String(mime == null ? '' : mime).trim().toLowerCase();
  if (!m) return '';
  if (SAFE_RASTER_MIMES.includes(m)) return m;
  return MIME_ALIASES[m] || '';
}

/** 원격·위험 스킴을 포함하는지 (방어적 문자열 검사) */
function hasUnsafeChars(v) {
  // 제어문자 · 공백 · 따옴표 · 꺾쇠 · 역슬래시가 섞인 URL 은 거부
  return /[\u0000-\u0020"'<>\\]/.test(v);
}

function normalizeDataImageSrc(v) {
  const m = /^data:([^,]*),([\s\S]*)$/i.exec(v);
  if (!m) return '';
  const meta = m[1];
  let payload = m[2];
  const parts = meta.split(';');
  const type = String(parts.shift() || '').trim().toLowerCase();
  const isBase64 = parts.some((p) => String(p).trim().toLowerCase() === 'base64');
  if (!isBase64) return '';                         // base64 아닌 data: URL 은 허용하지 않음
  payload = payload.replace(/\s+/g, '');
  if (!payload) return '';
  if (!/^[A-Za-z0-9+/=_-]+$/.test(payload)) return '';   // base64 문자만 허용
  if (type === 'image/svg+xml') return '';          // SVG(XSS 위험) — 계속 100% 차단
  const known = canonicalRasterMime(type);
  if (known) return `data:${known};base64,${payload}`;
  // MIME 없음 · application/octet-stream · image/x-emf·wmf·tiff 등 → 바이트로 실제 형식 판별(복원)
  const sniffed = sniffRasterMimeFromBase64(payload);
  if (sniffed) return `data:${sniffed};base64,${payload}`;
  return '';
}

function normalizeBlobSrc(v) {
  if (!/^blob:/i.test(v) || hasUnsafeChars(v)) return '';
  let u;
  try { u = new URL(v); } catch (_) { return ''; }
  if (u.protocol !== 'blob:') return '';
  if (!u.pathname || u.pathname.length < 2) return '';
  // blob:<origin>/<uuid> — 같은 출처(앱 자신이 만든 URL)만 허용.
  // blob:null/... 은 opaque origin(file:// 등) 문맥의 로컬 blob URL.
  let origin = '';
  try { origin = String(u.origin || ''); } catch (_) { origin = ''; }
  if (origin === '' || origin === 'null') return v;
  const loc = (typeof location !== 'undefined' && location && location.origin) ? String(location.origin) : '';
  if (loc && origin === loc) return v;
  return '';
}

/**
 * <img src> 로 쓸 수 있는 내장 이미지인지 판별하고 안전한 표준 URL 로 정규화한다.
 * @param {string} src 원본 src
 * @returns {string} 허용되면 정규화된 src, 차단이면 ''
 */
export function normalizeEmbeddedImageSrc(src) {
  const v = String(src == null ? '' : src).trim();
  if (!v) return '';
  if (/^data:/i.test(v)) return normalizeDataImageSrc(v);
  if (/^blob:/i.test(v)) return normalizeBlobSrc(v);
  // http:// · https:// · // · ftp:// · file:// · javascript: · 상대 경로 등은 모두 차단
  return '';
}

/** 허용 여부만 필요할 때 */
export function isAllowedEmbeddedImageSrc(src) {
  return normalizeEmbeddedImageSrc(src) !== '';
}

/**
 * 내장 이미지 가드가 켜져 있는 동안에만 DOMPurify 훅이 동작한다.
 * (같은 DOMPurify 인스턴스를 쓰는 Markdown·HTML 미리보기에는 영향 0 — 그쪽은 자기 훅 그대로)
 */
let guardActive = false;

/** 가드가 활성된 상태에서 동기 sanitize 를 실행한다. */
export function runWithImageGuard(fn) {
  const prev = guardActive;
  guardActive = true;
  try { return fn(); } finally { guardActive = prev; }
}

/**
 * DOMPurify 에 내장 이미지 가드 훅을 설치한다(모듈 공용 DOMPurify 인스턴스에 1회만).
 *  · uponSanitizeAttribute: <img src> · <svg><image href>(VML v:imagedata) 를 정규화하거나 속성 제거
 *  · afterSanitizeAttributes: 남은 <img> 가 허용 목록 밖이면 src 제거 + alt="[이미지 차단]" + data-blocked="1"
 */
export function installImageSrcGuard(DOMPurify) {
  if (!DOMPurify || typeof DOMPurify.addHook !== 'function') return;
  if (DOMPurify.__peekallImageGuardInstalled) return;
  try { DOMPurify.__peekallImageGuardInstalled = true; } catch (_) { /* noop */ }

  DOMPurify.addHook('uponSanitizeAttribute', (node, data) => {
    if (!guardActive) return;
    if (!node || !node.tagName || !data) return;
    const tag = String(node.tagName).toUpperCase();
    const name = String(data.attrName || '').toLowerCase();
    if (tag === 'IMG' && name === 'src') {
      const fixed = normalizeEmbeddedImageSrc(data.attrValue);
      if (fixed) data.attrValue = fixed;
      else data.keepAttr = false;
    } else if (tag === 'IMAGE' && (name === 'href' || name === 'xlink:href')) {
      const fixed = normalizeEmbeddedImageSrc(data.attrValue);
      if (fixed) data.attrValue = fixed;
      else data.keepAttr = false;
    }
  });

  DOMPurify.addHook('afterSanitizeAttributes', (node) => {
    if (!guardActive) return;
    if (!node || !node.tagName) return;
    const tag = String(node.tagName).toUpperCase();
    if (tag !== 'IMG') return;
    const src = node.getAttribute('src') || '';
    const fixed = normalizeEmbeddedImageSrc(src);
    if (fixed) {
      if (fixed !== src) node.setAttribute('src', fixed);
      return;
    }
    node.removeAttribute('src');
    node.setAttribute('alt', '[이미지 차단]');
    node.setAttribute('data-blocked', '1');
  });
}
