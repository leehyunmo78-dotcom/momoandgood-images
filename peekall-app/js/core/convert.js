// 바로뷰(PeekAll) — 클라이언트 전용 형식 변환 (100% 로컬 · 항상 새 사본 다운로드)
import { parseDelimited, serializeDelimited, csvToMarkdownTable, csvToJson } from './csv.js';
import { parseSubtitles, serializeSrt, serializeVtt, cuesToPlainText } from './srt.js';
import { formatJson, minifyJson, jsonToCsv } from './textformat.js';
import { mdToStandaloneHtml, mdToPlainText, htmlToPlainText } from './markdown.js';
import { baseNameOf } from './dom.js';

/** 각 텍스트 종류별로 제공하는 변환 목록 */
const CONVERSION_MAP = {
  md: ['md-html', 'md-txt'],
  csv: ['csv-json', 'csv-md', 'csv-tsv', 'txt-utf8'],
  tsv: ['csv-json', 'csv-md', 'tsv-csv', 'txt-utf8'],
  srt: ['srt-vtt', 'sub-txt'],
  vtt: ['vtt-srt', 'sub-txt'],
  json: ['json-pretty', 'json-min', 'json-csv', 'txt-utf8'],
  html: ['html-txt'],
  xml: ['txt-utf8'],
  yaml: ['txt-utf8'],
  txt: ['txt-utf8'],
  log: ['txt-utf8'],
  ini: ['txt-utf8'],
  cfg: ['txt-utf8'],
};

export function conversionsFor(kind) {
  return CONVERSION_MAP[kind] || [];
}

function ok(filename, mime, text) {
  return { ok: true, filename, mime, text };
}
function fail(messageKey, params = {}) {
  return { ok: false, messageKey, params };
}

/**
 * 변환 실행
 * @param {string} id 변환 id
 * @param {{kind:string, name:string, text:string}} doc
 * @param {string} [label] 같은 확장자 변형(정리/압축)에 붙일 파일명 라벨
 * @returns {{ok:true, filename:string, mime:string, text:string} | {ok:false, messageKey:string, params:object}}
 */
export function runConversion(id, doc, label = '') {
  const base = baseNameOf(doc.name || 'document');
  const text = doc.text == null ? '' : String(doc.text);
  const safeLabel = String(label || '').replace(/[\\/:*?"<>|]/g, '').slice(0, 16);
  try {
    switch (id) {
      case 'md-html':
        return ok(`${base}.html`, 'text/html;charset=utf-8', mdToStandaloneHtml(text, base));
      case 'md-txt': {
        const out = mdToPlainText(text);
        if (!out.trim()) return fail('convFail.empty');
        return ok(`${base}.txt`, 'text/plain;charset=utf-8', out);
      }
      case 'csv-json': {
        const delim = doc.kind === 'tsv' ? '\t' : ',';
        const r = csvToJson(text, delim);
        if (!r.ok) return fail(r.reason === 'empty' ? 'convFail.empty' : 'convFail.csv');
        return ok(`${base}.json`, 'application/json;charset=utf-8', r.json + '\n');
      }
      case 'csv-md': {
        const delim = doc.kind === 'tsv' ? '\t' : ',';
        const { rows } = parseDelimited(text, delim);
        const md = csvToMarkdownTable(rows);
        if (!md) return fail('convFail.empty');
        return ok(`${base}.md`, 'text/markdown;charset=utf-8', md + '\n');
      }
      case 'csv-tsv': {
        const { rows } = parseDelimited(text, ',');
        if (!rows.length) return fail('convFail.empty');
        return ok(`${base}.tsv`, 'text/tab-separated-values;charset=utf-8', serializeDelimited(rows, '\t') + '\r\n');
      }
      case 'tsv-csv': {
        const { rows } = parseDelimited(text, '\t');
        if (!rows.length) return fail('convFail.empty');
        return ok(`${base}.csv`, 'text/csv;charset=utf-8', serializeDelimited(rows, ',') + '\r\n');
      }
      case 'srt-vtt': {
        const p = parseSubtitles(text, 'srt');
        if (!p.cues.length) return fail('convFail.sub');
        return ok(`${base}.vtt`, 'text/vtt;charset=utf-8', serializeVtt(p.cues));
      }
      case 'vtt-srt': {
        const p = parseSubtitles(text, 'vtt');
        if (!p.cues.length) return fail('convFail.sub');
        return ok(`${base}.srt`, 'application/x-subrip;charset=utf-8', serializeSrt(p.cues));
      }
      case 'sub-txt': {
        const p = parseSubtitles(text, doc.kind === 'vtt' ? 'vtt' : 'srt');
        if (!p.cues.length) return fail('convFail.sub');
        return ok(`${base}.txt`, 'text/plain;charset=utf-8', cuesToPlainText(p.cues));
      }
      case 'json-pretty': {
        const r = formatJson(text);
        if (!r.ok) return fail('convFail.jsonInvalid', { line: r.error.line, column: r.error.column });
        return ok(`${base}_${safeLabel || 'pretty'}.json`, 'application/json;charset=utf-8', r.text + '\n');
      }
      case 'json-min': {
        const r = minifyJson(text);
        if (!r.ok) return fail('convFail.jsonInvalid', { line: r.error.line, column: r.error.column });
        return ok(`${base}_${safeLabel || 'min'}.json`, 'application/json;charset=utf-8', r.text + '\n');
      }
      case 'json-csv': {
        const r = jsonToCsv(text);
        if (!r.ok) {
          const key = r.reason === 'invalid-json' ? 'convFail.jsonInvalid' : `convFail.jsonCsv.${r.reason}`;
          return fail(key, { line: '', column: '' });
        }
        return ok(`${base}.csv`, 'text/csv;charset=utf-8', r.csv + '\r\n');
      }
      case 'html-txt': {
        const out = htmlToPlainText(text);
        if (!out.trim()) return fail('convFail.empty');
        return ok(`${base}.txt`, 'text/plain;charset=utf-8', out);
      }
      case 'txt-utf8':
        return ok(`${base}.txt`, 'text/plain;charset=utf-8', text);
      default:
        return fail('convFail.unsupported');
    }
  } catch (e) {
    return fail('convFail.unknown', { detail: String((e && e.message) || e).slice(0, 120) });
  }
}
