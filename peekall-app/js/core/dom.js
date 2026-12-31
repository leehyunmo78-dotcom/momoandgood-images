// 바로뷰(PeekAll) — 안전한 DOM 도우미 (untold text를 innerHTML로 넣지 않습니다)

const ESC = { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' };

/** HTML 특수문자 이스케이프 */
export function escapeHtml(value) {
  return String(value == null ? '' : value).replace(/[&<>"']/g, (c) => ESC[c]);
}

/**
 * DOM 요소 생성기.
 * attrs: { class, text, attrs: {...}, dataset: {...}, on: { click: fn } }
 */
export function el(tag, attrs = {}, ...children) {
  const node = document.createElement(tag);
  if (attrs) {
    if (attrs.class) node.className = attrs.class;
    if (attrs.text != null) node.textContent = String(attrs.text);
    if (attrs.title != null) node.title = String(attrs.title);
    if (attrs.attrs) {
      for (const [k, v] of Object.entries(attrs.attrs)) {
        if (v === false || v == null) continue;
        node.setAttribute(k, v === true ? '' : String(v));
      }
    }
    if (attrs.dataset) {
      for (const [k, v] of Object.entries(attrs.dataset)) node.dataset[k] = String(v);
    }
    if (attrs.on) {
      for (const [ev, fn] of Object.entries(attrs.on)) node.addEventListener(ev, fn);
    }
  }
  for (const child of children.flat()) {
    if (child == null || child === false) continue;
    node.append(child instanceof Node ? child : document.createTextNode(String(child)));
  }
  return node;
}

/**
 * 토큰 배열([{t, v}])을 색상 span으로 렌더 (모든 텍스트는 textContent로만 들어가 XSS 불가)
 */
export function renderTokens(container, tokens) {
  const frag = document.createDocumentFragment();
  for (const tok of tokens) {
    if (!tok.v) continue;
    if (!tok.t || tok.t === 'plain' || tok.t === 'ws') {
      frag.append(document.createTextNode(tok.v));
    } else {
      const span = document.createElement('span');
      span.className = `tok-${tok.t}`;
      span.textContent = tok.v;
      frag.append(span);
    }
  }
  container.append(frag);
}

/** 파일 크기 사람이 읽기 쉬운 문자열 */
export function formatBytes(n) {
  if (n == null || Number.isNaN(n)) return '';
  if (n < 1024) return `${n} B`;
  if (n < 1024 * 1024) return `${(n / 1024).toFixed(n < 10240 ? 1 : 0)} KB`;
  if (n < 1024 * 1024 * 1024) return `${(n / (1024 * 1024)).toFixed(1)} MB`;
  return `${(n / (1024 * 1024 * 1024)).toFixed(2)} GB`;
}

/** 확장자(소문자, 점 없이) */
export function extOf(name) {
  const s = String(name || '');
  const i = s.lastIndexOf('.');
  if (i <= 0 || i === s.length - 1) return '';
  return s.slice(i + 1).toLowerCase();
}

/** 확장자 붙은 기본 이름(base) 추출 */
export function baseNameOf(name) {
  const s = String(name || 'file');
  const i = s.lastIndexOf('.');
  return i > 0 ? s.slice(0, i) : s;
}
