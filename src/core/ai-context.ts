// Что видит ИИ: только СТРУКТУРА книги — листы, размеры, заголовки с буквами, типы столбцов,
// выделение, объединения. Значения ячеек уходят наружу, только если пользователь включил
// «Отправлять примеры строк» (5 или 20 строк текущего листа). Весь файл не отправляется никогда.
import { cellKey, colToLetters, rectToA1, type Rect } from './address';
import type { Workbook } from './workbook';

export type ColumnType = 'number' | 'date' | 'text' | 'bool' | 'mixed' | 'empty';

export interface AiColumn {
  letter: string;
  header?: string;
  type: ColumnType;
}

export interface AiSheet {
  name: string;
  rows: number;
  cols: number;
  hasHeader: boolean;
  columns: AiColumn[];
  merges?: string[];
  /** Примеры строк данных (только текущий лист и только если включено). */
  sampleRows?: (string | number | boolean | null)[][];
}

/** Другой открытый файл: только имя и структура листов — ни значений, ни примеров строк. */
export interface AiOtherFile {
  name: string;
  sheets: AiSheet[];
}

export interface AiBookContext {
  activeSheet: string;
  selection?: string;
  sheets: AiSheet[];
  /** Остальные открытые файлы (если их больше одного) — для переноса значений между файлами. */
  otherFiles?: AiOtherFile[];
}

const MAX_SHEETS = 50;
const MAX_COLS = 200;
const MAX_MERGES = 30;
const TYPE_SCAN_ROWS = 200;
const MAX_TEXT = 100;

/** Формат числа похож на дату: есть d/m/y, но это не «0.00%» и не текстовый «@». */
const isDateFormat = (f: unknown) => typeof f === 'string' && /[dmy]/i.test(f.replace(/"[^"]*"|\[[^\]]*\]/g, ''));

function columnType(wb: Workbook, sheet: number, col: number, first: number, rows: number): ColumnType {
  const seen = new Set<ColumnType>();
  const cells = wb.meta.get(sheet)!.cells;
  for (let r = first; r < Math.min(rows, first + TYPE_SCAN_ROWS); r++) {
    const v = wb.value(sheet, r, col);
    if (v === null || v === undefined || v === '') continue;
    if (typeof v === 'number') {
      const fmt = (cells.get(cellKey(r, col))?.style as { numFmt?: unknown } | undefined)?.numFmt;
      seen.add(isDateFormat(fmt) ? 'date' : 'number');
    } else if (typeof v === 'boolean') seen.add('bool');
    else seen.add('text'); // строки и ошибки формул
    if (seen.size > 1) return 'mixed';
  }
  return seen.size ? [...seen][0] : 'empty';
}

function sampleValue(v: unknown): string | number | boolean | null {
  if (v === null || v === undefined || v === '') return null;
  if (typeof v === 'number' || typeof v === 'boolean') return v;
  const s = typeof v === 'object' && 'value' in (v as object) ? String((v as { value: unknown }).value) : String(v);
  return s.length > MAX_TEXT ? `${s.slice(0, MAX_TEXT)}…` : s;
}

export function buildAiContext(wb: Workbook, activeSheet: number, selection: Rect | undefined, sampleRows: number): AiBookContext {
  const sheets: AiSheet[] = wb.order.slice(0, MAX_SHEETS).map((id) => {
    const { rows, cols } = wb.size(id);
    const hasHeader = wb.hasHeader(id);
    const headers = hasHeader ? wb.headers(id) : [];
    const first = hasHeader ? 1 : 0;
    const columns: AiColumn[] = [];
    for (let c = 0; c < Math.min(cols, MAX_COLS); c++) {
      const col: AiColumn = { letter: colToLetters(c), type: columnType(wb, id, c, first, rows) };
      if (headers[c]) col.header = headers[c];
      columns.push(col);
    }
    const sheet: AiSheet = { name: wb.sheetName(id), rows, cols, hasHeader, columns };
    const merges = wb.meta.get(id)!.merges;
    if (merges.length) sheet.merges = merges.slice(0, MAX_MERGES).map(rectToA1);
    if (id === activeSheet && sampleRows > 0) {
      sheet.sampleRows = [];
      for (let r = first; r < Math.min(rows, first + sampleRows); r++) {
        sheet.sampleRows.push(Array.from({ length: Math.min(cols, MAX_COLS) }, (_, c) => sampleValue(wb.value(id, r, c))));
      }
    }
    return sheet;
  });
  const ctx: AiBookContext = { activeSheet: wb.sheetName(activeSheet), sheets };
  if (selection) {
    const { rows, cols } = wb.size(activeSheet);
    // Выделение целых строк/столбцов приходит «до конца листа» — обрезаем по данным.
    const r = { ...selection, r2: Math.min(selection.r2, Math.max(rows - 1, selection.r1)), c2: Math.min(selection.c2, Math.max(cols - 1, selection.c1)) };
    ctx.selection = rectToA1(r);
  }
  return ctx;
}
