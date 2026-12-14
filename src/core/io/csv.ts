// CSV: автоопределение кодировки (UTF-8, UTF-8 с BOM, Windows-1251) и разделителя (; , табуляция).
import iconv from 'iconv-lite';
import type { RawCellContent } from 'hyperformula';
import { cellKey } from '../address';
import { t } from '../i18n';
import { emptyMeta } from '../meta';
import { Workbook } from '../workbook';

export type CsvEncoding = 'utf-8' | 'utf-8-bom' | 'windows-1251';

export function detectEncoding(bytes: Uint8Array): CsvEncoding {
  if (bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) return 'utf-8-bom';
  try {
    new TextDecoder('utf-8', { fatal: true }).decode(bytes);
    return 'utf-8';
  } catch {
    return 'windows-1251';
  }
}

export function decode(bytes: Uint8Array, enc: CsvEncoding): string {
  if (enc === 'windows-1251') return iconv.decode(Buffer.from(bytes), 'win1251');
  return new TextDecoder('utf-8').decode(enc === 'utf-8-bom' ? bytes.subarray(3) : bytes);
}

/** Разделитель, который даёт одинаковое (и наибольшее) число полей в первых строках. */
export function detectDelimiter(text: string): string {
  const lines = text.split(/\r?\n/).filter((l) => l.length > 0).slice(0, 20);
  let best = ';';
  let bestScore = -1;
  for (const d of [';', ',', '\t']) {
    const counts = lines.map((l) => splitLine(l, d).length);
    if (counts.length === 0 || counts[0] < 2) continue;
    const consistent = counts.filter((c) => c === counts[0]).length;
    const score = consistent * 1000 + counts[0];
    if (score > bestScore) {
      bestScore = score;
      best = d;
    }
  }
  return best;
}

function splitLine(line: string, d: string): string[] {
  return parseCsv(line, d)[0] ?? [];
}

/** Разбор CSV по RFC 4180: кавычки, удвоенные кавычки, переводы строк внутри кавычек. */
export function parseCsv(text: string, d: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let field = '';
  let inQ = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (inQ) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          field += '"';
          i++;
        } else inQ = false;
      } else field += ch;
    } else if (ch === '"' && field === '') inQ = true;
    else if (ch === d) {
      row.push(field);
      field = '';
    } else if (ch === '\n' || ch === '\r') {
      if (ch === '\r' && text[i + 1] === '\n') i++;
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
    } else field += ch;
  }
  if (field !== '' || row.length > 0) {
    row.push(field);
    rows.push(row);
  }
  return rows;
}

const NUM_RU = /^-?\d{1,3}(?:[  ]\d{3})+(?:,\d+)?$|^-?\d+(?:,\d+)?$/;
const NUM_DOT = /^-?\d+\.\d+$/;
const DATE_RU = /^(\d{2})\.(\d{2})\.(\d{4})$/;

/** Тип значения: «1 234,56» → число, «05.03.2026» → дата (число + формат), остальное — текст. */
export function convertValue(s: string, delimiter: string): { value: RawCellContent; date?: boolean } {
  const v = s.trim();
  if (v === '') return { value: null };
  if (/^(?:0\d+|\d{16,})$/.test(v)) return { value: "'" + v };
  if (NUM_RU.test(v)) return { value: Number(v.replace(/[  ]/g, '').replace(',', '.')) };
  if (delimiter !== ',' && NUM_DOT.test(v)) return { value: Number(v) };
  const m = DATE_RU.exec(v);
  if (m) {
    const ms = Date.UTC(Number(m[3]), Number(m[2]) - 1, Number(m[1]));
    const date = new Date(ms);
    if (date.getUTCFullYear() !== Number(m[3]) || date.getUTCMonth() + 1 !== Number(m[2]) || date.getUTCDate() !== Number(m[1])) return { value: "'" + v };
    if (!Number.isNaN(ms)) return { value: (ms - Date.UTC(1899, 11, 30)) / 86_400_000, date: true };
  }
  // Текст, начинающийся с «=», в CSV — не формула.
  return { value: v.startsWith('=') ? `'${v}` : s };
}

export function readCsv(bytes: Uint8Array, sheetName = t('io.defaultSheet')): { wb: Workbook; encoding: CsvEncoding; delimiter: string } {
  const encoding = detectEncoding(bytes);
  const text = decode(bytes, encoding);
  const delimiter = detectDelimiter(text);
  const rows = parseCsv(text, delimiter);
  const meta = emptyMeta(sheetName);
  const cells = rows.map((row, r) =>
    row.map((s, c) => {
      const { value, date } = convertValue(s, delimiter);
      if (date) meta.cells.set(cellKey(r, c), { style: { numFmt: 'dd.mm.yyyy' } });
      return value;
    }),
  );
  return { wb: Workbook.create([{ name: sheetName, cells, meta }]), encoding, delimiter };
}
