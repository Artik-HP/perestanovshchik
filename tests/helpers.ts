import type { RawCellContent } from 'hyperformula';
import { cellKey, parseRect } from '../src/core/address';
import { History } from '../src/core/history';
import { emptyMeta, type SheetMeta } from '../src/core/meta';
import { Workbook } from '../src/core/workbook';

export function book(sheets: Record<string, RawCellContent[][]>, meta: Record<string, Partial<SheetMeta>> = {}) {
  const wb = Workbook.create(
    Object.entries(sheets).map(([name, cells]) => ({ name, cells, meta: { ...emptyMeta(name), ...meta[name] } })),
  );
  return { wb, h: new History(wb) };
}

export const at = (wb: Workbook, sheet: string, a1: string) => {
  const r = parseRect(a1)!;
  return { sheet: wb.sheetId(sheet), row: r.r1, col: r.c1 };
};
export const formula = (wb: Workbook, sheet: string, a1: string) => wb.hf.getCellFormula(at(wb, sheet, a1));
export const value = (wb: Workbook, sheet: string, a1: string) => wb.hf.getCellValue(at(wb, sheet, a1));

/** Полный снимок книги: содержимое, формулы и оформление — для сравнения «до/после». */
export function snapshot(wb: Workbook) {
  return wb.order.map((id) => {
    const m = wb.meta.get(id)!;
    return {
      name: m.name,
      cells: trimGrid(wb.hf.getSheetSerialized(id)),
      meta: {
        cells: [...m.cells.entries()].sort(([a], [b]) => a.localeCompare(b)),
        colWidths: [...m.colWidths.entries()].sort((a, b) => a[0] - b[0]),
        rowHeights: [...m.rowHeights.entries()].sort((a, b) => a[0] - b[0]),
        merges: m.merges.map((r) => `${r.r1},${r.c1},${r.r2},${r.c2}`).sort(),
      },
    };
  });
}

function trimGrid(g: RawCellContent[][]): RawCellContent[][] {
  const rows = g.map((row) => {
    const r = row.map((v) => (v === undefined || v === '' ? null : v));
    while (r.length && r.at(-1) === null) r.pop();
    return r;
  });
  while (rows.length && rows.at(-1)!.length === 0) rows.pop();
  return rows;
}

export function styled(cells: [string, string][]) {
  const map = new Map<string, { style: Record<string, unknown> }>();
  for (const [a1, color] of cells) {
    const r = parseRect(a1)!;
    map.set(cellKey(r.r1, r.c1), { style: { fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: color } } } });
  }
  return map;
}
