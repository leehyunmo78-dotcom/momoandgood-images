// 바로뷰(PeekAll) — SRT / WebVTT 자막 파서 · 직렬화 · 변환

function normalizeNewlines(text) {
  return stripBom(String(text == null ? '' : text)).replace(/\r\n?/g, '\n');
}

function stripBom(text) {
  return text.charCodeAt(0) === 0xFEFF ? text.slice(1) : text;
}

/** "00:01:02,345" | "01:02.345" | "1:02" 등 → ms (실패 시 null) */
export function parseTimestamp(str) {
  const s = String(str || '').trim();
  const m = s.match(/^(?:(\d{1,3}):)?(\d{1,2}):(\d{1,2})(?:[,.](\d{1,3}))?$/);
  if (!m) return null;
  const h = m[1] ? parseInt(m[1], 10) : 0;
  const mi = parseInt(m[2], 10);
  const se = parseInt(m[3], 10);
  const msStr = (m[4] || '0').padEnd(3, '0').slice(0, 3);
  const ms = parseInt(msStr, 10);
  if (mi > 59 || se > 59) return null;
  return ((h * 60 + mi) * 60 + se) * 1000 + ms;
}

/** ms → "HH:MM:SS,mmm" (sep=',') 또는 "HH:MM:SS.mmm" (sep='.') */
export function formatTimestamp(ms, sep = ',') {
  if (ms == null || Number.isNaN(ms) || ms < 0) return `00:00:00${sep}000`;
  const total = Math.round(ms);
  const h = Math.floor(total / 3600000);
  const m = Math.floor((total % 3600000) / 60000);
  const s = Math.floor((total % 60000) / 1000);
  const r = total % 1000;
  const pad = (v, w) => String(v).padStart(w, '0');
  return `${pad(h, 2)}:${pad(m, 2)}:${pad(s, 2)}${sep}${pad(r, 3)}`;
}

function parseTimingLine(line) {
  const idx = line.indexOf('-->');
  if (idx < 0) return null;
  const left = line.slice(0, idx).trim();
  const right = line.slice(idx + 3).trim();
  const m = right.match(/^(\S+)(?:\s+(.*))?$/);
  if (!m) return null;
  const start = parseTimestamp(left);
  const end = parseTimestamp(m[1]);
  if (start == null || end == null) return null;
  return { start, end, settings: m[2] ? m[2].trim() : '' };
}

/**
 * SRT / VTT 파싱
 * @returns {{format:'srt'|'vtt', header:string, cues:Array<{id:string|null, start:number, end:number, settings:string, text:string}>, warnings:string[]}}
 */
export function parseSubtitles(text, format = null) {
  const s = normalizeNewlines(text);
  const warnings = [];
  let fmt = format;
  let header = '';
  let body = s;

  if (!fmt) fmt = /^WEBVTT/.test(s) ? 'vtt' : 'srt';

  if (fmt === 'vtt' && /^WEBVTT/.test(s)) {
    const hm = s.match(/^WEBVTT[^\n]*(?:\n(?:(?!\n)[^\n]*))*\n?/);
    if (hm) {
      header = hm[0].trimEnd();
      body = s.slice(hm[0].length);
    }
  }

  const blocks = body.split(/\n{2,}/);
  const cues = [];
  let badBlocks = 0;
  for (const rawBlock of blocks) {
    const block = rawBlock.replace(/^\n+|\n+$/g, '');
    if (!block.trim()) continue;
    const lines = block.split('\n');
    const first = lines[0].trim();
    if (fmt === 'vtt' && /^(NOTE|STYLE|REGION)\b/.test(first)) continue;

    let timing = null;
    let textLines = [];
    let id = null;
    if (first.includes('-->')) {
      timing = parseTimingLine(first);
      textLines = lines.slice(1);
    } else if (lines.length >= 2 && lines[1].includes('-->')) {
      id = first;
      timing = parseTimingLine(lines[1]);
      textLines = lines.slice(2);
    }
    if (!timing) {
      badBlocks++;
      continue;
    }
    cues.push({ id, start: timing.start, end: timing.end, settings: timing.settings, text: textLines.join('\n') });
  }
  if (badBlocks > 0) warnings.push('bad-blocks:' + badBlocks);
  // 종료 < 시작인 큐 경고
  if (cues.some((c) => c.end < c.start)) warnings.push('end-before-start');
  return { format: fmt, header, cues, warnings };
}

/** SRT 직렬화 */
export function serializeSrt(cues) {
  return cues
    .map((c, i) => `${i + 1}\n${formatTimestamp(c.start, ',')} --> ${formatTimestamp(c.end, ',')}\n${c.text}`)
    .join('\n\n') + (cues.length ? '\n' : '');
}

/** WebVTT 직렬화 */
export function serializeVtt(cues) {
  const out = ['WEBVTT', ''];
  for (const c of cues) {
    const setting = c.settings ? ` ${c.settings}` : '';
    out.push(`${formatTimestamp(c.start, '.')} --> ${formatTimestamp(c.end, '.')}${setting}`);
    out.push(c.text);
    out.push('');
  }
  return out.join('\n');
}

/** 자막 태그(<i>, <v Bob>, {\an8} 등) 제거한 표시용 텍스트 */
export function stripCueTags(text) {
  return String(text || '')
    .replace(/\{\\[^}]*\}/g, '')
    .replace(/<[^>]+>/g, '')
    .trim();
}

/** 대사만 뽑은 깨끗한 텍스트 스크립트 */
export function cuesToPlainText(cues) {
  return cues
    .map((c) => stripCueTags(c.text))
    .filter((t) => t.length > 0)
    .join('\n\n') + (cues.length ? '\n' : '');
}
