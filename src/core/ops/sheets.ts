// Новые листы из готовой таблицы: список из ячейки построчно, итоги под группами, столбец — на свой лист,
// листы рядом; а также порядок листов в книге. Исходные таблицы не меняются.
import { z } from 'zod';
import { colToLetters } from '../address';
import { OpError } from '../errors';
import { t } from '../i18n';
import { isEmptyContent, type Workbook } from '../workbook';
import { zColumn, zSheet } from './common';
import { asNumber } from './condition';
import { MAX_GROUPS } from './fill';
import { normKey } from './keys';
import { allColumns, columnsIn, EMPTY, hasFormulas, needHeader, outCell, piece, shown, splitText, text, title, writeSheet, zResultSheet, type OutCell } from './reshape';
import { defineOp } from './types';

const widthsOf = (wb: Workbook, sheet: number, cols: number[]) => cols.map((c) => wb.meta.get(sheet)!.colWidths.get(c));
const labels = (wb: Workbook, sheet: number, cols: number[]) => cols.map((c) => wb.colLabel(sheet, c)).join(', ');

// ───────────────────────── список в ячейке → строки ─────────────────────────

const SEPARATORS = ['\n', ';', ',', '|', '/'];

/** Какой знак делит списки в столбце: тот, что встречается в наибольшем числе ячеек. */
function guessSeparator(cells: string[]): string {
  const hits = SEPARATORS.map((s) => cells.filter((c) => c.includes(s)).length);
  const best = Math.max(...hits);
  return best ? SEPARATORS[hits.indexOf(best)] : ',';
}

export const splitToRows = defineOp({
  name: 'splitToRows',
  title: t('op.splitToRows.title'),
  description: t('op.splitToRows.desc'),
  schema: z.object({ sheet: zSheet, column: zColumn, separator: z.string().min(1).max(10).optional().describe(t('schema.rowsSeparator')), to: zResultSheet }),
  check(wb, p) {
    columnsIn(wb, wb.sheetId(p.sheet), [p.column]);
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const [col] = columnsIn(wb, sheet, [p.column]);
    const first = wb.hasHeader(sheet) ? 1 : 0;
    const { rows } = wb.size(sheet);
    const cols = allColumns(wb, sheet);
    const data = Array.from({ length: rows - first }, (_, i) => first + i);
    const separator = p.separator ?? guessSeparator(data.map((r) => shown(wb, sheet, r, col)));
    const grid: OutCell[][] = first ? [cols.map((c) => outCell(wb, sheet, 0, c))] : [];
    let count = 0;
    for (const r of data) {
      const row = cols.map((c) => outCell(wb, sheet, r, c));
      const parts = splitText(shown(wb, sheet, r, col).replace(/\r/g, ''), separator).filter(Boolean);
      if (separator === '\n') parts.splice(0, parts.length, ...shown(wb, sheet, r, col).split(/\r?\n/).map((x) => x.trim()).filter(Boolean));
      if (parts.length < 2) grid.push(row);
      else {
        count++;
        for (const x of parts) grid.push(row.map((c, i) => (i === col ? { v: piece(x), style: c.style } : c)));
      }
    }
    const label = wb.colLabel(sheet, col);
    if (!count) return { description: t('op.splitToRows.none', { col: label }), overwritten: 0, notes: [] };
    const notes = [t('note.splitRepeated')];
    if (hasFormulas(wb, sheet, cols)) notes.push(t('note.valuesOnly'));
    const name = writeSheet(wb, p.to ?? t('op.splitToRows.sheet'), grid, widthsOf(wb, sheet, cols));
    return { description: t('op.splitToRows.done', { col: label, count, rows: grid.length - first, sheet: name }), overwritten: 0, notes };
  },
});

// ───────────────────────── итоги под группами ─────────────────────────

/** Excel принимает в функции не больше 255 значений, а в формуле — 8192 знака: длиннее файл открылся бы с ошибкой. */
const MAX_ARGS = 200;

export const insertTotals = defineOp({
  name: 'insertTotals',
  title: t('op.insertTotals.title'),
  description: t('op.insertTotals.desc'),
  schema: z.object({
    sheet: zSheet,
    column: zColumn.describe(t('schema.totalsBy')),
    sum: z.array(zColumn).min(1).describe(t('schema.totalsSum')),
    grand: z.boolean().default(true).describe(t('schema.totalsGrand')),
    to: zResultSheet,
  }),
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    needHeader(wb, sheet);
    const [col] = columnsIn(wb, sheet, [p.column]);
    if (columnsIn(wb, sheet, p.sum).includes(col)) throw new OpError('pivotSameColumn');
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const [col] = columnsIn(wb, sheet, [p.column]);
    const sum = columnsIn(wb, sheet, p.sum);
    const cols = allColumns(wb, sheet);
    const { rows } = wb.size(sheet);
    const groups = new Map<string, { name: string; rows: OutCell[][] }>();
    for (let r = 1; r < rows; r++) {
      const row = cols.map((c) => {
        const cell = outCell(wb, sheet, r, c);
        // SUM молча пропускает число, записанное текстом, и итог вышел бы меньше настоящего.
        const n = sum.includes(c) && typeof cell.v === 'string' ? asNumber(wb.value(sheet, r, c)) : null;
        return n === null ? cell : { ...cell, v: n };
      });
      if (row.every((c) => c.v === null)) continue;
      const name = shown(wb, sheet, r, col);
      const g = groups.get(normKey(name)) ?? { name, rows: [] };
      groups.set(normKey(name), g);
      g.rows.push(row);
    }
    if (!groups.size) throw new OpError('noRows');
    const grid: OutCell[][] = [cols.map((c) => outCell(wb, sheet, 0, c))];
    const bold = (style: OutCell['style']) => ({ ...style, font: { ...(style?.font as object | undefined), bold: true } });
    /** Строка итога: подпись в столбце группы, формулы — под своими числами. */
    const total = (label: string, like: OutCell[], formula: (letter: string) => string): OutCell[] =>
      cols.map((c) => (c === col ? text(label, bold(undefined)) : sum.includes(c) ? { v: formula(colToLetters(c)), style: bold(like[c].style) } : EMPTY));
    const lines: number[] = [];
    // Строки одной группы ставим рядом, иначе под итогом оказались бы чужие строки.
    for (const g of groups.values()) {
      const from = grid.length + 1;
      grid.push(...g.rows);
      const until = grid.length;
      grid.push(total(t('op.insertTotals.label', { name: g.name || t('op.insertTotals.noName') }), g.rows[0], (l) => `=SUM(${l}${from}:${l}${until})`));
      lines.push(grid.length);
    }
    if (p.grand)
      grid.push(
        total(t('op.insertTotals.grand'), grid[1], (l) =>
          // Итогов слишком много для списка: в столбце каждое число есть дважды — само и в итоге своей группы.
          lines.length > MAX_ARGS ? `=SUM(${l}2:${l}${grid.length})/2` : `=SUM(${lines.map((n) => `${l}${n}`).join(',')})`,
        ),
      );
    const notes = hasFormulas(wb, sheet, cols) ? [t('note.valuesOnly')] : [];
    const name = writeSheet(wb, p.to ?? t('op.insertTotals.sheet'), grid, widthsOf(wb, sheet, cols));
    return { description: t('op.insertTotals.done', { col: wb.colLabel(sheet, col), sum: labels(wb, sheet, sum), count: groups.size, sheet: name }), overwritten: 0, notes };
  },
});

// ───────────────────────── каждый столбец на свой лист ─────────────────────────

export const columnsToSheets = defineOp({
  name: 'columnsToSheets',
  title: t('op.columnsToSheets.title'),
  description: t('op.columnsToSheets.desc'),
  schema: z.object({
    sheet: zSheet,
    columns: z.array(zColumn).min(1).max(MAX_GROUPS).describe(t('schema.sheetPerColumn')),
    keep: z.array(zColumn).min(1).describe(t('schema.sheetKeep')),
    skipEmpty: z.boolean().default(true).describe(t('schema.sheetSkipEmpty')),
  }),
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    needHeader(wb, sheet);
    const keep = columnsIn(wb, sheet, p.keep);
    if (columnsIn(wb, sheet, p.columns).some((c) => keep.includes(c))) throw new OpError('pivotSameColumn');
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const keep = columnsIn(wb, sheet, p.keep);
    const list = columnsIn(wb, sheet, p.columns);
    const { rows } = wb.size(sheet);
    const notes = hasFormulas(wb, sheet, [...keep, ...list]) ? [t('note.valuesOnly')] : [];
    const names = list.map((c) => {
      const cols = [...keep, c];
      const grid = [cols.map((x) => outCell(wb, sheet, 0, x))];
      for (let r = 1; r < rows; r++) {
        if (p.skipEmpty ? isEmptyContent(wb.raw(sheet, r, c)) : cols.every((x) => isEmptyContent(wb.raw(sheet, r, x)))) continue;
        grid.push(cols.map((x) => outCell(wb, sheet, r, x)));
      }
      return writeSheet(wb, title(wb, sheet, c), grid, widthsOf(wb, sheet, cols));
    });
    return { description: t('op.columnsToSheets.done', { cols: labels(wb, sheet, list), sheets: names.map((n) => `«${n}»`).join(', ') }), overwritten: 0, notes };
  },
});

// ───────────────────────── листы рядом ─────────────────────────

export const sheetsSideBySide = defineOp({
  name: 'sheetsSideBySide',
  title: t('op.sheetsSideBySide.title'),
  description: t('op.sheetsSideBySide.desc'),
  schema: z.object({ sheets: z.array(z.string().min(1)).min(2).optional().describe(t('schema.sideSheets')), to: zResultSheet }),
  check(wb, p) {
    if (sideList(wb, p.sheets).length < 2) throw new OpError('sideNothing');
  },
  apply(wb, p) {
    const ids = sideList(wb, p.sheets);
    const seen = new Map<string, number>();
    for (const id of ids) for (const h of new Set(wb.headers(id).map(normKey))) seen.set(h, (seen.get(h) ?? 0) + 1);
    const height = Math.max(...ids.map((id) => wb.size(id).rows));
    const grid: OutCell[][] = Array.from({ length: height }, () => []);
    const widths: (number | undefined)[] = [];
    let at = 0;
    ids.forEach((id, i) => {
      if (i > 0) {
        at++; // пустой столбец между таблицами
        widths.push(undefined);
      }
      const { rows, cols } = wb.size(id);
      const header = wb.hasHeader(id);
      for (let r = 0; r < height; r++) {
        while (grid[r].length < at) grid[r].push(EMPTY);
        for (let c = 0; c < cols; c++) {
          const cell = r < rows ? outCell(wb, id, r, c) : EMPTY;
          const h = r === 0 && header ? wb.headers(id)[c] : '';
          // «Остаток» есть на обоих листах — к названию добавляется лист, иначе столбцы не различить.
          grid[r].push(h && seen.get(normKey(h))! > 1 ? text(`${h} (${wb.sheetName(id)})`, cell.style) : cell);
        }
      }
      widths.push(...widthsOf(wb, id, allColumns(wb, id)));
      at += cols;
    });
    const names = ids.map((id) => `«${wb.sheetName(id)}»`).join(', ');
    const notes = [t('note.sideByRow')];
    if (ids.some((id) => hasFormulas(wb, id, allColumns(wb, id)))) notes.push(t('note.valuesOnly'));
    const name = writeSheet(wb, p.to ?? t('op.sheetsSideBySide.sheet'), grid, widths);
    return { description: t('op.sheetsSideBySide.done', { sheets: names, sheet: name }), overwritten: 0, notes };
  },
});

const sideList = (wb: Workbook, names: string[] | undefined): number[] =>
  (names ? [...new Set(names.map((n) => wb.sheetId(n)))] : [...wb.order]).filter((id) => wb.size(id).rows > 0);

// ───────────────────────── порядок листов ─────────────────────────

export const orderSheets = defineOp({
  name: 'orderSheets',
  title: t('op.orderSheets.title'),
  description: t('op.orderSheets.desc'),
  schema: z.object({
    preset: z.enum(['alphabetical', 'reverse']).optional().describe(t('schema.sheetsPreset')),
    order: z.array(z.string().min(1)).min(1).optional().describe(t('schema.sheetsOrder')),
  }),
  check(wb, p) {
    p.order?.forEach((n) => wb.sheetId(n));
    if (!p.order === !p.preset) throw new OpError('orderSheetsHow');
    if (wb.order.length < 2) throw new OpError('orderSheetsOne');
  },
  apply(wb, p) {
    const named = [...new Set((p.order ?? []).map((n) => wb.sheetId(n)))];
    // Числа сравниваются как числа: «Лист 2» раньше «Лист 10».
    const byName = (a: number, b: number) => wb.sheetName(a).localeCompare(wb.sheetName(b), 'ru', { sensitivity: 'base', numeric: true });
    const next = p.order ? [...named, ...wb.order.filter((id) => !named.includes(id))] : p.preset === 'reverse' ? [...wb.order].reverse() : [...wb.order].sort(byName);
    if (next.every((id, i) => id === wb.order[i])) return { description: t('op.orderSheets.none'), overwritten: 0, notes: [] };
    wb.metaW(wb.order[0]); // как у moveSheet: шаг попадает в журнал отмены
    wb.order = next;
    return { description: t('op.orderSheets.done', { sheets: wb.sheetNames().map((n) => `«${n}»`).join(', ') }), overwritten: 0, notes: [] };
  },
});
