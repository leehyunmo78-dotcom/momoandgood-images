// 바로뷰(PeekAll) — Markdown 안전 렌더링 (marked → DOMPurify) · HTML → 텍스트 추출 · 단독 HTML 내보내기
import { marked } from '../../vendor/marked/marked.esm.js';
import DOMPurify from '../../vendor/dompurify/purify.es.mjs';
import { escapeHtml } from './dom.js';

const PURIFY_CONFIG = {
  ALLOWED_TAGS: [
    'p', 'br', 'hr', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6',
    'ul', 'ol', 'li', 'blockquote', 'pre', 'code',
    'strong', 'em', 'del', 's', 'a', 'img',
    'table', 'thead', 'tbody', 'tr', 'th', 'td',
    'input', 'span', 'sup', 'sub',
  ],
  ALLOWED_ATTR: ['href', 'title', 'alt', 'src', 'class', 'start', 'type', 'checked', 'disabled', 'align', 'colspan', 'rowspan'],
  ALLOW_DATA_ATTR: false,
  ALLOWED_URI_REGEXP: /^(?:(?:https?|mailto):|#)/i,
  FORBID_TAGS: ['style', 'script', 'iframe', 'object', 'embed', 'form', 'button', 'select', 'textarea', 'meta', 'link', 'base', 'svg', 'math', 'video', 'audio', 'source'],
  FORBID_ATTR: ['style', 'srcset', 'action', 'formaction', 'xlink:href', 'onerror', 'onload'],
  KEEP_CONTENT: true,
};

let hooksInstalled = false;
// v3.5.1: DOMPurify 훅은 인스턴스 공용이라 다른 모듈(DOCX 페이지 보기·간편 읽기)의 sanitize 때도 불린다.
//         이 훅은 Markdown·HTML 미리보기 정화 중에만 동작하도록 범위를 좁힌다(내장 blob: 이미지 오차단 방지).
let mdHooksActive = false;
function runWithMdHooks(fn) {
  const prev = mdHooksActive;
  mdHooksActive = true;
  try { return fn(); } finally { mdHooksActive = prev; }
}
function installHooks() {
  if (hooksInstalled) return;
  hooksInstalled = true;
  DOMPurify.addHook('afterSanitizeAttributes', (node) => {
    if (!mdHooksActive) return;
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
      }
    }
    if (tag === 'IMG') {
      const src = node.getAttribute('src') || '';
      const okData = /^data:image\/(png|jpe?g|gif|webp|bmp);base64,/i.test(src);
      if (!okData) {
        // 외부 이미지는 불러오지 않음(100% 오프라인 · 프라이버시) — alt 글자만 남김
        node.removeAttribute('src');
        const alt = node.getAttribute('alt') || '';
        node.setAttribute('alt', `${alt} [외부 이미지 차단]`.trim());
      }
    }
    if (tag === 'INPUT') {
      // 작업 목록 체크박스: 읽기 전용으로만
      node.setAttribute('disabled', '');
      if (node.getAttribute('type') !== 'checkbox') node.removeAttribute('type');
    }
  });
}

/** Markdown → 정화된 HTML 문자열 */
export function renderMarkdown(md) {
  installHooks();
  const src = String(md == null ? '' : md);
  let raw = '';
  try {
    raw = marked.parse(src, { gfm: true, breaks: true, async: false });
  } catch (_) {
    raw = `<pre>${escapeHtml(src)}</pre>`;
  }
  if (typeof raw !== 'string') raw = String(raw);
  return runWithMdHooks(() => DOMPurify.sanitize(raw, PURIFY_CONFIG));
}

/* ---- HTML 미리보기용 정화 (샌드박스 iframe에 "추가로" 넣을 조각) ----
   - 스크립트·폼·iframe·object·svg·meta 등 전부 제거 (내용도 함께 제거)
   - a[href] 제거: 샌드박스 안에서도 외부로 이동 요청이 생기지 않게 링크를 무력화
   - style 태그/속성은 허용하되 iframe 자체 CSP(default-src 'none')가 외부 요청을 막음 */
const HTML_PREVIEW_CONFIG = {
  ALLOWED_TAGS: [
    'style', 'div', 'span', 'section', 'article', 'header', 'footer', 'nav', 'main', 'aside',
    'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'p', 'a', 'img',
    'ul', 'ol', 'li', 'table', 'thead', 'tbody', 'tfoot', 'tr', 'th', 'td', 'caption', 'colgroup', 'col',
    'b', 'i', 'u', 's', 'strong', 'em', 'small', 'big', 'code', 'pre', 'blockquote', 'hr', 'br',
    'figure', 'figcaption', 'details', 'summary', 'label', 'dl', 'dt', 'dd', 'mark', 'sub', 'sup',
    'abbr', 'time', 'wbr', 'center', 'del', 'ins', 'kbd', 'q', 'cite', 'address', 'font',
  ],
  ALLOWED_ATTR: [
    'src', 'alt', 'title', 'class', 'id', 'style', 'width', 'height', 'colspan', 'rowspan', 'align', 'valign',
    'type', 'start', 'reversed', 'checked', 'disabled', 'lang', 'dir', 'rel', 'name', 'value', 'placeholder',
    'for', 'rows', 'cols', 'span', 'cellpadding', 'cellspacing', 'border', 'bgcolor', 'color', 'size', 'face', 'open', 'datetime',
  ],
  ALLOW_DATA_ATTR: false,
  ALLOWED_URI_REGEXP: /^(?:(?:https?|mailto|tel):|#)/i,
  FORBID_TAGS: ['script', 'iframe', 'object', 'embed', 'form', 'input', 'button', 'select', 'textarea', 'meta', 'link', 'base', 'svg', 'math', 'audio', 'video', 'source', 'track', 'template', 'noscript', 'canvas', 'dialog', 'frame', 'frameset', 'applet'],
  FORBID_ATTR: ['href', 'target', 'action', 'formaction', 'srcset', 'xlink:href', 'background', 'poster', 'onerror', 'onload'],
  // 금지 태그의 내용은 통째로 제거 (텍스트 노드는 유지)
  FORBID_CONTENTS: ['script', 'iframe', 'object', 'embed', 'form', 'input', 'button', 'select', 'textarea', 'noscript', 'svg', 'math', 'audio', 'video', 'template', 'canvas', 'dialog', 'frame', 'frameset', 'applet', 'title', 'head'],
};

export function sanitizeHtmlFragment(html) {
  installHooks();
  return runWithMdHooks(() => DOMPurify.sanitize(String(html == null ? '' : html), HTML_PREVIEW_CONFIG));
}

const BLOCK_TAGS = new Set([
  'P', 'DIV', 'SECTION', 'ARTICLE', 'HEADER', 'FOOTER', 'MAIN', 'ASIDE', 'NAV',
  'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'BLOCKQUOTE', 'PRE', 'UL', 'OL', 'LI',
  'TABLE', 'THEAD', 'TBODY', 'TFOOT', 'HR', 'FIGURE', 'FIGCAPTION', 'ADDRESS', 'DL', 'DT', 'DD',
]);

/**
 * HTML → 안전한 일반 텍스트 추출 (DOMParser는 스크립트를 실행하지 않음)
 * script/style 등은 제거한 뒤 텍스트만 뽑습니다.
 */
export function htmlToPlainText(html) {
  const s = String(html == null ? '' : html);
  const doc = new DOMParser().parseFromString(s, 'text/html');
  doc.querySelectorAll('script,style,noscript,template,svg,iframe,object,embed,canvas,head').forEach((n) => n.remove());
  let out = '';
  function walk(node) {
    if (node.nodeType === 3) { out += node.nodeValue; return; }
    if (node.nodeType !== 1) return;
    const tag = node.tagName.toUpperCase();
    if (tag === 'BR') { out += '\n'; return; }
    if (tag === 'TR') {
      const cells = Array.from(node.children).filter((c) => c.tagName === 'TD' || c.tagName === 'TH');
      const texts = cells.map((c) => (c.textContent || '').replace(/\s+/g, ' ').trim());
      if (texts.some((t) => t.length > 0)) out += texts.join(' | ') + '\n';
      return;
    }
    if (tag === 'TD' || tag === 'TH') return; // TR에서 처리
    const block = BLOCK_TAGS.has(tag);
    if (block) out += '\n';
    if (tag === 'LI') out += '- ';
    for (const c of node.childNodes) walk(c);
    if (block) out += '\n';
  }
  if (doc.body) for (const c of doc.body.childNodes) walk(c);
  const res = out.replace(/[ \t]+\n/g, '\n').replace(/\n{3,}/g, '\n\n').trim();
  return res ? res + '\n' : '';
}

/** Markdown → 서식 없는 일반 텍스트 (정화된 HTML에서 추출) */
export function mdToPlainText(md) {
  return htmlToPlainText(renderMarkdown(md));
}

/** Markdown → 스크립트 없는 단독 HTML 문서 */
export function mdToStandaloneHtml(md, title = 'document') {
  const body = renderMarkdown(md);
  return `<!doctype html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src data:; style-src 'unsafe-inline';">
<title>${escapeHtml(title)}</title>
<style>
  :root { color-scheme: light dark; }
  body { margin: 0; background: #FFFBF6; color: #2B2D42; font-family: "Pretendard", "Noto Sans KR", -apple-system, BlinkMacSystemFont, "Segoe UI", "Apple SD Gothic Neo", "Malgun Gothic", sans-serif; line-height: 1.7; }
  .doc { max-width: 760px; margin: 0 auto; padding: 48px 24px 72px; }
  h1, h2, h3 { line-height: 1.3; letter-spacing: -0.01em; }
  h1 { font-size: 30px; border-bottom: 2px solid #E8E4F5; padding-bottom: 10px; }
  h2 { font-size: 22px; margin-top: 34px; }
  code { background: #F1EEFA; border-radius: 6px; padding: 2px 6px; font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace; font-size: 0.92em; }
  pre { background: #1F2230; color: #ECEEF7; padding: 16px 18px; border-radius: 14px; overflow: auto; }
  pre code { background: transparent; padding: 0; color: inherit; }
  blockquote { margin: 18px 0; padding: 10px 18px; border-left: 4px solid #7C93FF; background: #F4F6FF; border-radius: 0 12px 12px 0; }
  table { border-collapse: collapse; width: 100%; margin: 16px 0; }
  th, td { border: 1px solid #E4E0F0; padding: 8px 12px; text-align: left; }
  th { background: #F4F6FF; }
  img { max-width: 100%; height: auto; border-radius: 10px; }
  hr { border: none; border-top: 1px solid #E4E0F0; margin: 28px 0; }
  @media print { body { background: #fff; } .doc { max-width: none; padding: 0; } }
</style>
</head>
<body>
<main class="doc">
${body}
</main>
</body>
</html>
`;
}
