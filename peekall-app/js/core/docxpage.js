// 바로뷰(PeekAll) — Phase 3: Word(.docx/.docm) A4 페이지 보기 (100% 로컬 · 외부 전송 0)
// docx-preview 0.4.1 (Apache-2.0, vendor/docx-preview) + JSZip 3.10.1 (MIT 선택, vendor/jszip) 로컬 번들.
// 보안 원칙:
//   · 매크로(vbaProject)·ActiveX·OLE·altChunk·외부 관계가 제거된 "정화 사본 ZIP"만 넘긴다 (office.js parseDocx).
//   · 외부 이미지·외부 글꼴·iframe(altChunk) 없음: renderAltChunks:false, useBase64URL:true, CSP connect-src 'none'.
//   · 렌더 결과의 CSS는 @import·@font-face·비-로컬 url()을 지우고, 본문 DOM은 DOMPurify 화이트리스트로 재정화한다.
import DOMPurify from '../../vendor/dompurify/purify.es.mjs';
import { installImageSrcGuard, runWithImageGuard } from './imgurl.js';

export const DOCX_PAGE_MAX_HTML = 16 * 1024 * 1024; // 정화 전 HTML 상한 (초과 시 간편 읽기로 정직하게 대체)
const DOCX_PAGE_MAX_CSS = 3 * 1024 * 1024;

export const DOCX_PAGE_OPTIONS = {
  className: 'docx',
  inWrapper: true,
  ignoreWidth: false,
  ignoreHeight: false,
  ignoreFonts: false,
  breakPages: true,
  ignoreLastRenderedPageBreak: true,
  renderHeaders: true,
  renderFooters: true,
  renderFootnotes: true,
  renderEndnotes: true,
  renderComments: false,
  renderChanges: false,
  renderAltChunks: false, // altChunk(iframe) 렌더 금지 — 정화 ZIP에서도 제거되지만 이중 차단
  useBase64URL: true,     // blob: 대신 data: (CSP img-src data: 허용, 원격 URL 없음)
  trimXmlDeclaration: true,
  debug: false,
  experimental: false,
  hideWrapperOnPrint: false,
};

/* ---------- CSS 정화: docx-preview가 만든 스타일은 모두 .docx-wrapper/.docx 아래로 스코프됨 ---------- */
function removeAtBlock(css, atName) {
  let out = css;
  const needle = atName.toLowerCase();
  let from = 0;
  for (;;) {
    const i = out.toLowerCase().indexOf(needle, from);
    if (i < 0) break;
    const open = out.indexOf('{', i);
    if (open < 0) { out = out.slice(0, i); break; }
    let depth = 0;
    let j = open;
    for (; j < out.length; j++) {
      const c = out[j];
      if (c === '{') depth++;
      else if (c === '}') { depth--; if (depth === 0) { j++; break; } }
    }
    out = out.slice(0, i) + out.slice(j);
    from = i;
  }
  return out;
}

export function sanitizeDocxCss(input) {
  let s = String(input == null ? '' : input);
  if (s.length > DOCX_PAGE_MAX_CSS) s = s.slice(0, DOCX_PAGE_MAX_CSS);
  s = s.replace(/\/\*[\s\S]*?\*\//g, '');
  s = s.replace(/@import[^;]*(?:;|$)/gi, '');
  s = removeAtBlock(s, '@font-face'); // 외장/인코딩 글꼴 주입 차단 (font-src 'self' 유지)
  s = removeAtBlock(s, '@charset');
  // url(...) 은 로컬 data:/blob: 만 허용 (원격 http(s)·상대 경로·file 등은 none)
  s = s.replace(/url\(\s*(['"]?)([\s\S]*?)\1\s*\)/gi, (m, _q, u) => {
    const v = String(u || '').trim();
    if (/^(?:data:(?:image|font)\/|blob:)/i.test(v)) return m;
    return 'none';
  });
  // Symbol/Wingdings 글꼴 전용(사설 영역) 글머리표 문자를 보편 유니코드로 바꿔 기기 글꼴에서도 보이게 한다.
  // docx-preview는 \uF0B7 같은 사설 문자를 CSS에 그대로 넣기도 하고 \f0b7 이스케이프로 넣기도 한다 — 둘 다 처리.
  s = s
    .replace(/[\uF0B7]/g, '\u2022')
    .replace(/[\uF0A7]/g, '\u25AA')
    .replace(/[\uF0D8]/g, '\u27A2')
    .replace(/[\uF0FC]/g, '\u2714')
    .replace(/[\uF06E]/g, '\u25A0')
    .replace(/[\uF075]/g, '\u25C6')
    .replace(/\\0*f0b7/gi, '\u2022')
    .replace(/\\0*f0a7/gi, '\u25aa')
    .replace(/\\0*f0d8/gi, '\u27a2')
    .replace(/\\0*f0fc/gi, '\u2714')
    .replace(/\\0*f06e/gi, '\u25a0')
    .replace(/\\0*f075/gi, '\u25c6');
  // 남은 위험 토큰 무력화
  s = s
    .replace(/expression\s*\(/gi, 'x(')
    .replace(/javascript\s*:/gi, 'x:')
    .replace(/vbscript\s*:/gi, 'x:')
    .replace(/behavior\s*:/gi, 'x:')
    .replace(/-moz-binding/gi, 'x-binding');
  return s;
}

/* ---------- 본문 정화 (DOMPurify) ---------- */
let hooksInstalled = false;
function installDocxPurifyHooks() {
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
    if (node.hasAttribute && node.hasAttribute('style')) {
      const st = node.getAttribute('style') || '';
      const bad = /expression\s*\(|javascript\s*:|vbscript\s*:|-moz-binding|behavior\s*:|url\s*\(\s*['"]?(?!(?:data:|blob:))/i.test(st);
      if (bad) node.removeAttribute('style');
    }
  });
  installImageSrcGuard(DOMPurify); // v3.5.1: 내장 사진 100% 허용(안전) · 외부·SVG 100% 차단
}

export const DOCX_PAGE_PURIFY = {
  ADD_ATTR: ['target'],
  FORBID_TAGS: [
    'style', 'script', 'iframe', 'frame', 'frameset', 'object', 'embed', 'applet', 'portal',
    'form', 'input', 'button', 'textarea', 'select', 'option', 'optgroup',
    'meta', 'link', 'base', 'template', 'noscript', 'audio', 'video', 'source', 'track',
    'dialog', 'canvas', 'xmp', 'plaintext', 'listing', 'marquee',
  ],
  FORBID_ATTR: ['srcset', 'action', 'formaction', 'poster', 'background', 'srcdoc', 'ping', 'autofocus', 'contenteditable'],
  ALLOW_DATA_ATTR: false,
  ALLOW_ARIA_ATTR: false,
  ALLOW_UNKNOWN_PROTOCOLS: false,
  // v3.5.1: 내장 이미지 — 표준 MIME(+별칭은 uponSanitizeAttribute 에서 표준으로 정규화) · data:font · 같은 출처 blob:(가드는 imgurl.js)
  ALLOWED_URI_REGEXP: /^(?:(?:https?|mailto):|#|data:image\/(?:png|jpeg|jpg|pjpeg|x-png|gif|webp|bmp|x-ms-bmp);base64,|data:font\/[a-z0-9.+-]+;base64,|blob:)/i,
};

export function sanitizeDocxPageHtml(html) {
  installDocxPurifyHooks();
  return runWithImageGuard(() => DOMPurify.sanitize(String(html == null ? '' : html), DOCX_PAGE_PURIFY));
}

/**
 * Word 문서를 A4 페이지 보기로 렌더한다.
 * @param {Uint8Array} safeZip  매크로·ActiveX·외부관계가 제거된 정화 사본 ZIP (office.js parseDocx().safeZip)
 * @param {HTMLElement} bodyHost  페이지가 그려질 컨테이너
 * @param {HTMLElement} styleHost  docx-preview가 만든 CSS를 받는 컨테이너
 * @returns {Promise<{ok:boolean, pages:number, reason?:string}>}
 */
export async function renderDocxPage(safeZip, bodyHost, styleHost) {
  const lib = (typeof window !== 'undefined' && window.docx) || null;
  const hasZip = typeof window !== 'undefined' && typeof window.JSZip === 'function';
  if (!lib || typeof lib.renderAsync !== 'function' || !hasZip || !safeZip) {
    return { ok: false, pages: 0, reason: 'lib-missing' };
  }
  const data = safeZip instanceof Uint8Array ? safeZip : new Uint8Array(safeZip);
  await lib.renderAsync(data, bodyHost, styleHost, DOCX_PAGE_OPTIONS);

  // 1) CSS 정화 + 단일 <style>로 교체
  const cssParts = [];
  for (const st of Array.from(styleHost.querySelectorAll('style'))) cssParts.push(st.textContent || '');
  const css = sanitizeDocxCss(cssParts.join('\n'));
  const styleEl = document.createElement('style');
  styleEl.className = 'docx-page-style';
  styleEl.textContent = css;
  styleHost.replaceChildren(styleEl);

  // 2) 본문 DOM 재정화
  const rawHtml = bodyHost.innerHTML;
  if (rawHtml.length > DOCX_PAGE_MAX_HTML) throw new Error('docx-page-too-large');
  const clean = sanitizeDocxPageHtml(rawHtml);
  bodyHost.innerHTML = clean;

  const pages = bodyHost.querySelectorAll('.docx-wrapper > section.docx').length;
  return { ok: true, pages, css };
}

export const __docxPageInternals = { sanitizeDocxCss, removeAtBlock };
