// 바로뷰(PeekAll) — JSON · XML · YAML 정리/검증 + 안전한 구문 강조 토큰화
// 원칙: untrusted 텍스트는 절대 HTML로 주입하지 않고 토큰 배열 → textContent로만 렌더합니다.

import { serializeDelimited } from './csv.js';

/* ============================== JSON ============================== */

function posToLineCol(text, pos) {
  let line = 1;
  let col = 1;
  const end = Math.min(pos == null ? text.length : pos, text.length);
  for (let i = 0; i < end; i++) {
    if (text.charCodeAt(i) === 10) { line++; col = 1; } else col++;
  }
  return { line, column: col };
}

function jsonErrorInfo(text, err) {
  const msg = String((err && err.message) || 'Invalid JSON');
  let pos = null;
  const mPos = msg.match(/position\s+(\d+)/i);
  if (mPos) pos = parseInt(mPos[1], 10);
  let line = null;
  let column = null;
  const mLine = msg.match(/line\s+(\d+)\s+column\s+(\d+)/i);
  if (mLine) {
    line = parseInt(mLine[1], 10);
    column = parseInt(mLine[2], 10);
  } else if (pos != null) {
    const lc = posToLineCol(text, pos);
    line = lc.line;
    column = lc.column;
  } else {
    // 최신 V8 메시지에는 위치가 없는 경우가 있어(예: "Unexpected token '}', ... is not valid JSON"),
    // 자체 스캐너로 첫 오류 위치를 찾아 행·열을 계산한다.
    const loc = scanJsonError(text);
    if (loc) {
      const lc = posToLineCol(text, loc.pos);
      line = lc.line;
      column = lc.column;
    }
  }
  return { message: msg.replace(/^JSON\.parse:\s*/, ''), line, column };
}

/** JSON 구문 스캐너: 첫 오류 위치(pos)와 사람이 읽을 메시지를 반환 (성공 시 null) */
function scanJsonError(source) {
  const s = String(source || '');
  const n = s.length;
  let i = 0;
  const fail = (message, pos) => { throw { __jsonErr: true, message, pos: pos == null ? i : pos }; };
  const ws = () => { while (i < n && (s[i] === ' ' || s[i] === '\t' || s[i] === '\n' || s[i] === '\r')) i++; };
  const parseString = () => {
    const start = i;
    i++;
    while (i < n) {
      const c = s[i];
      if (c === '\\') {
        const nx = s[i + 1];
        if (nx === undefined) fail('Unterminated string', start);
        if ('"\\/bfnrt'.includes(nx)) { i += 2; continue; }
        if (nx === 'u') {
          if (!/^[0-9a-fA-F]{4}$/.test(s.slice(i + 2, i + 6))) fail('Invalid Unicode escape', i);
          i += 6;
          continue;
        }
        fail('Invalid escape character', i);
      }
      if (c === '"') { i++; return; }
      if (c < ' ') fail('Unescaped control character in string', i);
      i++;
    }
    fail('Unterminated string', start);
  };
  const parseNumber = () => {
    const start = i;
    if (s[i] === '-') i++;
    if (s[i] === '0') i++;
    else if (s[i] >= '1' && s[i] <= '9') { while (i < n && s[i] >= '0' && s[i] <= '9') i++; }
    else fail('Invalid number', start);
    if (s[i] === '.') { i++; if (!(s[i] >= '0' && s[i] <= '9')) fail('Invalid number', i); while (i < n && s[i] >= '0' && s[i] <= '9') i++; }
    if (s[i] === 'e' || s[i] === 'E') {
      i++;
      if (s[i] === '+' || s[i] === '-') i++;
      if (!(s[i] >= '0' && s[i] <= '9')) fail('Invalid number', i);
      while (i < n && s[i] >= '0' && s[i] <= '9') i++;
    }
  };
  const parseValue = () => {
    ws();
    if (i >= n) fail('Unexpected end of JSON input', i);
    const c = s[i];
    if (c === '{') return parseObject();
    if (c === '[') return parseArray();
    if (c === '"') return parseString();
    if (c === '-' || (c >= '0' && c <= '9')) return parseNumber();
    if (s.startsWith('true', i)) { i += 4; return; }
    if (s.startsWith('false', i)) { i += 5; return; }
    if (s.startsWith('null', i)) { i += 4; return; }
    fail(`Unexpected token '${c}'`, i);
  };
  const parseObject = () => {
    i++;
    ws();
    if (s[i] === '}') { i++; return; }
    for (;;) {
      ws();
      if (s[i] !== '"') fail(s[i] === '}' ? 'Trailing comma in object' : 'Expected double-quoted property name', i);
      parseString();
      ws();
      if (s[i] !== ':') fail("Expected ':' after property name", i);
      i++;
      parseValue();
      ws();
      if (s[i] === ',') { i++; continue; }
      if (s[i] === '}') { i++; return; }
      fail("Expected ',' or '}'", i);
    }
  };
  const parseArray = () => {
    i++;
    ws();
    if (s[i] === ']') { i++; return; }
    for (;;) {
      parseValue();
      ws();
      if (s[i] === ',') { i++; continue; }
      if (s[i] === ']') { i++; return; }
      fail("Expected ',' or ']'", i);
    }
  };
  try {
    ws();
    parseValue();
    ws();
    if (i < n) fail('Unexpected non-whitespace character after JSON', i);
    return null;
  } catch (e) {
    if (e && e.__jsonErr) return { pos: e.pos, message: e.message };
    return null;
  }
}

/**
 * JSON 검증 + 예쁘게 정리
 * @returns {{ok:true, text:string} | {ok:false, error:{message:string, line:number|null, column:number|null}}}
 */
export function formatJson(text) {
  const src = String(text == null ? '' : text).replace(/^\uFEFF/, '');
  if (!src.trim()) return { ok: false, error: { message: 'Empty input', line: 1, column: 1 } };
  try {
    const value = JSON.parse(src);
    return { ok: true, text: JSON.stringify(value, null, 2) };
  } catch (err) {
    return { ok: false, error: jsonErrorInfo(src, err) };
  }
}

/** JSON 검증 + 한 줄로 압축 */
export function minifyJson(text) {
  const src = String(text == null ? '' : text).replace(/^\uFEFF/, '');
  if (!src.trim()) return { ok: false, error: { message: 'Empty input', line: 1, column: 1 } };
  try {
    const value = JSON.parse(src);
    return { ok: true, text: JSON.stringify(value) };
  } catch (err) {
    return { ok: false, error: jsonErrorInfo(src, err) };
  }
}

export function validateJson(text) {
  return formatJson(text);
}

/**
 * JSON 값 → CSV (최상위가 '평평한 객체의 배열'일 때만)
 * @returns {{ok:true, csv:string, columns:string[], records:number} | {ok:false, reason:'invalid-json'|'not-array'|'empty'|'nested'}}
 */
export function jsonToCsv(text) {
  let value;
  try {
    value = JSON.parse(String(text == null ? '' : text).replace(/^\uFEFF/, ''));
  } catch (_) {
    return { ok: false, reason: 'invalid-json' };
  }
  if (!Array.isArray(value)) return { ok: false, reason: 'not-array' };
  if (value.length === 0) return { ok: false, reason: 'empty' };
  const keys = [];
  const seen = new Set();
  for (const item of value) {
    if (!item || typeof item !== 'object' || Array.isArray(item)) return { ok: false, reason: 'nested' };
    for (const k of Object.keys(item)) {
      if (!seen.has(k)) { seen.add(k); keys.push(k); }
    }
  }
  for (const item of value) {
    for (const k of keys) {
      const v = item[k];
      if (v !== null && typeof v === 'object') return { ok: false, reason: 'nested' };
    }
  }
  const rows = [keys.slice()];
  for (const item of value) {
    rows.push(keys.map((k) => {
      const v = item[k];
      if (v === undefined || v === null) return '';
      return String(v);
    }));
  }
  return { ok: true, csv: serializeDelimited(rows, ','), columns: keys, records: value.length };
}

/** JSON 문자열 토큰화 (색상 강조용) */
export function tokenizeJson(str) {
  const out = [];
  const s = String(str == null ? '' : str);
  let i = 0;
  const n = s.length;
  while (i < n) {
    const ch = s[i];
    if (ch === '"') {
      let j = i + 1;
      while (j < n) {
        if (s[j] === '\\') { j += 2; continue; }
        if (s[j] === '"') { j++; break; }
        j++;
      }
      let k = j;
      while (k < n && (s[k] === ' ' || s[k] === '\t')) k++;
      const isKey = s[k] === ':';
      out.push({ t: isKey ? 'key' : 'string', v: s.slice(i, j) });
      i = j;
      continue;
    }
    if ((ch >= '0' && ch <= '9') || (ch === '-' && s[i + 1] >= '0' && s[i + 1] <= '9')) {
      let j = i + 1;
      while (j < n && /[0-9eE+\-.]/.test(s[j])) j++;
      out.push({ t: 'number', v: s.slice(i, j) });
      i = j;
      continue;
    }
    if (/[a-zA-Z]/.test(ch)) {
      let j = i + 1;
      while (j < n && /[a-zA-Z]/.test(s[j])) j++;
      out.push({ t: 'literal', v: s.slice(i, j) });
      i = j;
      continue;
    }
    if (/\s/.test(ch)) {
      let j = i + 1;
      while (j < n && /\s/.test(s[j])) j++;
      out.push({ t: 'ws', v: s.slice(i, j) });
      i = j;
      continue;
    }
    out.push({ t: 'punct', v: ch });
    i++;
  }
  return out;
}

/* ============================== XML ============================== */

/** DOCTYPE / ENTITY 검사 (XXE·billion laughs 방어: 파싱 전에 즉시 거부) */
export function findDoctypeOrEntity(text) {
  const s = String(text == null ? '' : text);
  const d = s.match(/<!DOCTYPE/i);
  const e = s.match(/<!ENTITY/i);
  if (d) return { found: true, kind: 'DOCTYPE' };
  if (e) return { found: true, kind: 'ENTITY' };
  return { found: false, kind: null };
}

/**
 * XML 파싱 (브라우저 DOMParser, DTD/엔티티는 사전에 차단)
 * @returns {{ok:true, doc:Document} | {ok:false, error:string}}
 */
export function parseXml(text) {
  const s = String(text == null ? '' : text).replace(/^\uFEFF/, '');
  if (findDoctypeOrEntity(s).found) return { ok: false, error: 'doctype' };
  if (!s.trim()) return { ok: false, error: 'empty' };
  try {
    const doc = new DOMParser().parseFromString(s, 'application/xml');
    const pe = doc.getElementsByTagName('parsererror');
    if (pe && pe.length > 0) return { ok: false, error: (pe[0].textContent || 'parsererror').slice(0, 200) };
    if (!doc.documentElement) return { ok: false, error: 'no-root' };
    return { ok: true, doc };
  } catch (e) {
    return { ok: false, error: String((e && e.message) || e).slice(0, 200) };
  }
}

function xmlEscapeText(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}
function xmlEscapeAttr(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');
}

function serializeXmlNode(node, level, lines) {
  const pad = '  '.repeat(level);
  if (node.nodeType === 1) {
    const tag = node.nodeName;
    let attrs = '';
    for (const a of Array.from(node.attributes)) attrs += ` ${a.name}="${xmlEscapeAttr(a.value)}"`;
    const children = Array.from(node.childNodes);
    const hasElementChild = children.some((c) => c.nodeType === 1);
    if (children.length === 0) {
      lines.push(`${pad}<${tag}${attrs}/>`);
      return;
    }
    if (!hasElementChild) {
      const txt = children.map((c) => (c.nodeType === 3 ? c.nodeValue : c.nodeType === 4 ? c.nodeValue : '')).join('');
      if (txt.trim() === '') { lines.push(`${pad}<${tag}${attrs}/>`); return; }
      lines.push(`${pad}<${tag}${attrs}>${xmlEscapeText(txt.trim())}</${tag}>`);
      return;
    }
    lines.push(`${pad}<${tag}${attrs}>`);
    for (const c of children) {
      if (c.nodeType === 1) serializeXmlNode(c, level + 1, lines);
      else if (c.nodeType === 3) {
        const t = c.nodeValue.trim();
        if (t) lines.push(`${pad}  ${xmlEscapeText(t)}`);
      } else if (c.nodeType === 4) {
        lines.push(`${pad}  <![CDATA[${String(c.nodeValue).replace(/\]\]>/g, ']]]]><![CDATA[>')}]]>`);
      } else if (c.nodeType === 7) {
        lines.push(`${pad}  <?${c.target} ${c.data}?>`);
      } else if (c.nodeType === 8) {
        lines.push(`${pad}  <!--${String(c.nodeValue).replace(/--/g, '- -')}-->`);
      }
    }
    lines.push(`${pad}</${tag}>`);
  }
}

/** XML 문서 → 예쁘게 정리된 문자열 */
export function prettyXml(doc) {
  const lines = ['<?xml version="1.0" encoding="UTF-8"?>'];
  for (const c of Array.from(doc.childNodes)) {
    if (c.nodeType === 1) serializeXmlNode(c, 0, lines);
  }
  return lines.join('\n');
}

/** 마크업(HTML/XML) 소스 하이라이트 토큰화 */
export function tokenizeMarkup(src) {
  const s = String(src == null ? '' : src);
  const out = [];
  const re = /<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>|<![^>]*>|<\/?[A-Za-z][^<>]*?(?:"[^"]*"|'[^']*'|[^'">])*?>|[^<]+|</g;
  let m;
  while ((m = re.exec(s)) !== null) {
    const v = m[0];
    if (v.startsWith('<!--') || v.startsWith('<!') || v.startsWith('<?')) {
      out.push({ t: 'comment', v });
    } else if (v.startsWith('<')) {
      tokenizeTag(v, out);
    } else {
      out.push({ t: 'text', v });
    }
    if (re.lastIndex === m.index) re.lastIndex++;
  }
  return out;
}

function tokenizeTag(tag, out) {
  const close = tag.match(/^<\/\s*([^\s>]+)/);
  if (close) {
    out.push({ t: 'punct', v: '</' });
    out.push({ t: 'tag', v: close[1] });
    const rest = tag.slice(close[0].length);
    if (rest) out.push({ t: 'punct', v: rest });
    return;
  }
  const open = tag.match(/^<\s*([^\s/>]+)/);
  if (!open) { out.push({ t: 'punct', v: tag }); return; }
  out.push({ t: 'punct', v: '<' });
  out.push({ t: 'tag', v: open[1] });
  let rest = tag.slice(1 + open[1].length);
  const attrRe = /(\s+)([^\s=/>]+)(?:\s*(=)\s*("(?:[^"]*)"|'(?:[^']*)'|[^\s>]+))?/g;
  let m;
  let lastIdx = 0;
  while ((m = attrRe.exec(rest)) !== null) {
    out.push({ t: 'ws', v: m[1] });
    out.push({ t: 'attr', v: m[2] });
    if (m[4] != null) {
      out.push({ t: 'punct', v: '=' });
      out.push({ t: 'string', v: m[4] });
    }
    lastIdx = m.index + m[0].length;
  }
  const tail = rest.slice(lastIdx);
  if (tail) out.push({ t: 'punct', v: tail });
}

/* ============================== YAML ============================== */

/** YAML 기본 검사: 들여쓰기 탭 표시 등 간단한 경고만 */
export function yamlBasicCheck(text) {
  const warnings = [];
  const lines = String(text == null ? '' : text).replace(/^\uFEFF/, '').split(/\r?\n/);
  let tabIndent = 0;
  for (const line of lines) {
    if (/^[ \t]*\t/.test(line) && line.trim() !== '' && !line.trimStart().startsWith('#')) tabIndent++;
  }
  if (tabIndent > 0) warnings.push('tabs:' + tabIndent);
  return warnings;
}

/** YAML 구문 강조 토큰화 (줄 단위, 완전한 YAML 파서가 아닌 표시용) */
export function tokenizeYaml(src) {
  const lines = String(src == null ? '' : src).split(/\n/);
  const out = [];
  for (let li = 0; li < lines.length; li++) {
    const line = lines[li];
    if (li > 0) out.push({ t: 'ws', v: '\n' });
    if (!line.trim()) continue;
    // 주석만 있는 줄
    const cm = line.match(/^(\s*)(#.*)$/);
    if (cm) {
      if (cm[1]) out.push({ t: 'ws', v: cm[1] });
      out.push({ t: 'comment', v: cm[2] });
      continue;
    }
    const lead = line.match(/^(\s*)(-\s+)?/);
    if (lead && lead[0]) out.push({ t: 'ws', v: lead[0] });
    let rest = line.slice(lead ? lead[0].length : 0);
    if (!rest) continue;
    // key: value
    const kv = rest.match(/^("(?:[^"\\]|\\.)*"|'(?:[^']|'')*'|[^:#\n][^:\n]*?)(:)(\s+|$)/);
    if (kv && !/^[-#]/.test(rest)) {
      out.push({ t: 'key', v: kv[1] });
      out.push({ t: 'punct', v: kv[2] });
      if (kv[3]) out.push({ t: 'ws', v: kv[3] });
      rest = rest.slice(kv[0].length);
      tokenizeYamlValue(rest, out);
      continue;
    }
    tokenizeYamlValue(rest, out);
  }
  return out;
}

function tokenizeYamlValue(val, out) {
  if (!val) return;
  // 끝 주석 분리 (따옴표 밖 '#' 앞 공백)
  let comment = '';
  let inS = false;
  let inD = false;
  for (let i = 0; i < val.length; i++) {
    const c = val[i];
    if (c === "'" && !inD) inS = !inS;
    else if (c === '"' && !inS) inD = !inD;
    else if (c === '#' && !inS && !inD && (i === 0 || /\s/.test(val[i - 1]))) {
      comment = val.slice(i);
      val = val.slice(0, i);
      break;
    }
  }
  const m = val.match(/^(\s*)("(?:[^"\\]|\\.)*"|'(?:[^']|'')*')(\s*)$/);
  if (m) {
    if (m[1]) out.push({ t: 'ws', v: m[1] });
    out.push({ t: 'string', v: m[2] });
    if (m[3]) out.push({ t: 'ws', v: m[3] });
  } else if (/^\s*(true|false|null|yes|no|on|off|~)\s*$/i.test(val)) {
    out.push({ t: 'literal', v: val });
  } else if (/^\s*-?\d+(\.\d+)?([eE][+-]?\d+)?\s*$/.test(val)) {
    out.push({ t: 'number', v: val });
  } else if (val) {
    out.push({ t: 'string', v: val });
  }
  if (comment) out.push({ t: 'comment', v: comment });
}
