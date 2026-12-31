// 바로뷰(PeekAll) — CSV / TSV (RFC 4180 준수 파서·직렬화·변환)

/** BOM 제거 */
function stripBom(text) {
  if (text.charCodeAt(0) === 0xFEFF) return text.slice(1);
  return text;
}

/**
 * RFC 4180 파서 — 따옴표 안의 쉼표·줄바꿈·"" 이스케이프 처리
 * @param {string} text
 * @param {string} delim
 * @returns {{rows: string[][], warnings: string[]}}
 */
export function parseDelimited(text, delim = ',') {
  const s = stripBom(String(text == null ? '' : text));
  const rows = [];
  const warnings = [];
  let row = [];
  let field = '';
  let inQuotes = false;
  let quotedField = false;
  let i = 0;
  const n = s.length;

  while (i < n) {
    const ch = s[i];
    if (inQuotes) {
      if (ch === '"') {
        if (s[i + 1] === '"') { field += '"'; i += 2; continue; }
        inQuotes = false;
        i++;
        continue;
      }
      field += ch;
      i++;
      continue;
    }
    if (ch === '"' && field === '' && !quotedField) {
      inQuotes = true;
      quotedField = true;
      i++;
      continue;
    }
    if (ch === delim) {
      row.push(field);
      field = '';
      quotedField = false;
      i++;
      continue;
    }
    if (ch === '\r' || ch === '\n') {
      if (ch === '\r' && s[i + 1] === '\n') i += 2; else i++;
      row.push(field);
      field = '';
      quotedField = false;
      rows.push(row);
      row = [];
      continue;
    }
    field += ch;
    i++;
  }
  if (inQuotes) warnings.push('unterminated-quote');
  if (field !== '' || row.length > 0) {
    row.push(field);
    rows.push(row);
  }
  // 완전히 빈 마지막 행 정리(파일 끝 개행으로 생긴 빈 행)
  return { rows, warnings };
}

function needsQuote(value, delim) {
  return value.includes(delim) || value.includes('"') || value.includes('\n') || value.includes('\r') || /^\s|\s$/.test(value);
}

/** RFC 4180 직렬화 (따옴표 필요 시 "" 이스케이프) */
export function serializeDelimited(rows, delim = ',') {
  return rows
    .map((row) =>
      row
        .map((cell) => {
          const v = cell == null ? '' : String(cell);
          if (needsQuote(v, delim)) return `"${v.replace(/"/g, '""')}"`;
          return v;
        })
        .join(delim)
    )
    .join('\r\n');
}

/** 쉼표/탭 구분자 자동 추정 (첫 5줄 기준, 따옴표 무시 간단 계산) */
export function guessDelimiter(text) {
  const sample = String(text || '').split(/\r?\n/).slice(0, 5).join('\n');
  const counts = { ',': 0, '\t': 0, ';': 0, '|': 0 };
  let inQ = false;
  for (let i = 0; i < sample.length; i++) {
    const c = sample[i];
    if (c === '"') inQ = !inQ;
    else if (!inQ && counts[c] != null) counts[c]++;
  }
  let best = ',';
  for (const k of Object.keys(counts)) if (counts[k] > counts[best]) best = k;
  return best;
}

/** 행·열을 균일한 사각형으로 패딩 */
export function padRows(rows) {
  const cols = rows.reduce((m, r) => Math.max(m, r.length), 0);
  return rows.map((r) => (r.length === cols ? r : r.concat(new Array(cols - r.length).fill(''))));
}

function mdEscapeCell(v) {
  return String(v == null ? '' : v)
    .replace(/\\/g, '\\\\')
    .replace(/\|/g, '\\|')
    .replace(/\r?\n/g, '<br>');
}

/** CSV 행 → Markdown 표 (첫 줄을 머리글로) */
export function csvToMarkdownTable(rows) {
  if (!rows || rows.length === 0) return '';
  const width = rows.reduce((m, r) => Math.max(m, r.length), 0);
  if (width === 0) return '';
  const norm = rows.map((r) => {
    const copy = r.slice();
    while (copy.length < width) copy.push('');
    return copy;
  });
  const header = norm[0];
  const lines = [];
  lines.push('| ' + header.map(mdEscapeCell).join(' | ') + ' |');
  lines.push('| ' + header.map(() => '---').join(' | ') + ' |');
  for (let i = 1; i < norm.length; i++) {
    lines.push('| ' + norm[i].map(mdEscapeCell).join(' | ') + ' |');
  }
  return lines.join('\n');
}

/**
 * CSV(행 배열) → JSON 문자열 (첫 줄 머리글을 키로 사용, 값은 문자열 그대로)
 * @returns {{ok:true, json:string, columns:number, records:number} | {ok:false, reason:string}}
 */
export function rowsToJson(rows) {
  if (!rows || rows.length === 0) return { ok: false, reason: 'empty' };
  const header = rows[0].map((h, i) => (String(h).trim() === '' ? `col_${i + 1}` : String(h).trim()));
  // 머리글 중복 시 접미사
  const seen = new Map();
  const keys = header.map((h) => {
    const c = seen.get(h) || 0;
    seen.set(h, c + 1);
    return c === 0 ? h : `${h}_${c + 1}`;
  });
  const records = [];
  for (let r = 1; r < rows.length; r++) {
    const row = rows[r];
    const obj = {};
    for (let c = 0; c < keys.length; c++) obj[keys[c]] = row[c] == null ? '' : String(row[c]);
    records.push(obj);
  }
  return { ok: true, json: JSON.stringify(records, null, 2), columns: keys.length, records: records.length };
}

export function csvToJson(text, delim = ',') {
  const { rows } = parseDelimited(text, delim);
  return rowsToJson(rows);
}
