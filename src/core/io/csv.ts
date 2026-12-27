// CSV: автоопределение кодировки (UTF-8, UTF-8 с BOM, Windows-1251) и разделителя (; , табуляция).
import iconv from 'iconv-lite';
import type { RawCellContent } from 'hyperformula';
import { cellKey } from '../address';
import { t } from '../i18n';
import { emptyMeta } from '../meta';
import { Workbook } from '../workbook';

export type CsvEncoding = 'utf-8' | 'utf-8-bom' | 'utf-16' | 'windows-1251';

export function detectEncoding(bytes: Uint8Array): CsvEncoding {
  if (bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) return 'utf-8-bom';
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return 'utf-16';
  try {
    new TextDecoder('utf-8', { fatal: true }).decode(bytes);
    return 'utf-8';
  } catch {
    return 'windows-1251';
  }
}

export function decode(bytes: Uint8Array, enc: CsvEncoding): string {
  if (enc === 'windows-1251') return iconv.decode(Buffer.from(bytes), 'win1251');
  if (enc === 'utf-16') return new TextDecoder('utf-16le').decode(bytes);
  return new TextDecoder('utf-8').decode(enc === 'utf-8-bom' ? bytes.subarray(3) : bytes);
}

/**
 * Разделитель, который чаще всего даёт одинаковое число полей в первых строках. Первая строка может
 * быть заголовком отчёта без разделителей — так сохраняет текст 1С, — поэтому считаем по всем.
 */
export function detectDelimiter(text: string): string {
  const lines = text.split(/\r?\n/).filter((l) => l.length > 0).slice(0, 20);
  let best = ';';
  let bestScore = -1;
  for (const d of ['\t', ';', ',']) {
    const counts = lines.map((l) => splitLine(l, d).length);
    const freq = new Map<number, number>();
    for (const c of counts) if (c > 1) freq.set(c, (freq.get(c) ?? 0) + 1);
    if (!freq.size) continue;
    const [fields, consistent] = [...freq].reduce((a, b) => (b[1] > a[1] || (b[1] === a[1] && b[0] > a[0]) ? b : a));
    // Запятые в тексте одной-двух строк — ещё не таблица.
    if (d === ',' && consistent * 2 < lines.length) continue;
    const score = consistent * 1000 + fields;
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

// Разделитель тысяч — пробел, неразрывный (так пишет 1С) или узкий неразрывный.
const NUM_RU = /^-?\d{1,3}(?:[ \u00a0\u202f]\d{3})+(?:,\d+)?$|^-?\d+(?:,\d+)?$/;
const NUM_DOT = /^-?\d+\.\d+$/;
const DATE_RU = /^(\d{2})\.(\d{2})\.(\d{4})$/;

/** Тип значения: «1 234,56» → число, «05.03.2026» → дата (число + формат), остальное — текст. */
export function convertValue(s: string, delimiter: string): { value: RawCellContent; date?: boolean } {
  const v = s.trim();
  if (v === '') return { value: null };
  if (/^(?:0\d+|\d{16,})$/.test(v)) return { value: "'" + v };
  if (NUM_RU.test(v)) return { value: Number(v.replace(/[ \u00a0\u202f]/g, '').replace(',', '.')) };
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

/** Вид числа, как он записан в тексте: «1 012,50» → #,##0.00. */
export function numFmtOf(text: string): string | undefined {
  const s = text.trim();
  const decimals = /[.,](\d+)$/.exec(s)?.[1].length ?? 0;
  const grouped = /\d\s\d/.test(s);
  return decimals || grouped ? `${grouped ? '#,##0' : '0'}${decimals ? `.${'0'.repeat(decimals)}` : ''}` : undefined;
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
      const numFmt = date ? 'dd.mm.yyyy' : typeof value === 'number' ? numFmtOf(s) : undefined;
      if (numFmt) meta.cells.set(cellKey(r, c), { style: { numFmt } });
      return value;
    }),
  );
  return { wb: Workbook.create([{ name: sheetName, cells, meta }]), encoding, delimiter };
}
