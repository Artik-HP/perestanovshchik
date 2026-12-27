// Старые книги Excel (95, 97–2003, XML 2003, xlsb) и таблицы ODF — через SheetJS.
import * as XLSX from 'xlsx';
import * as cptable from 'xlsx/dist/cpexcel.full.mjs';
import type { RawCellContent } from 'hyperformula';
import { cellKey } from '../address';
import { OpError } from '../errors';
import { emptyMeta, type CellMeta } from '../meta';
import { protectText } from '../text';
import type { SheetInput } from '../workbook';

// Без таблиц кодировок кириллица из Excel 95 превращается в «кракозябры».
XLSX.set_cptable(cptable);

export interface LegacyBook {
  sheets: SheetInput[];
  names: { name: string; ref: string }[];
  macros: boolean;
}

export function readLegacy(bytes: Uint8Array): LegacyBook {
  let book: XLSX.WorkBook;
  try {
    book = XLSX.read(bytes, { type: 'array', cellFormula: true, cellNF: true, cellStyles: true, cellDates: false, cellText: true, bookVBA: true, codepage: 1251 });
  } catch (e) {
    throw /password|encrypt/i.test((e as Error).message) ? new OpError('encryptedFile') : e;
  }
  const sheets = book.SheetNames.flatMap((name) => {
    const ws = book.Sheets[name];
    if (!ws || (ws['!type'] && ws['!type'] !== 'sheet')) return [];
    const meta = emptyMeta(name);
    const cells: RawCellContent[][] = [];
    for (const [addr, cell] of Object.entries(ws) as [string, XLSX.CellObject][]) {
      if (addr[0] === '!') continue;
      const { r, c } = XLSX.utils.decode_cell(addr);
      const cm: CellMeta = {};
      const style: Record<string, unknown> = {};
      const row = (cells[r] ??= []);
      if (cell.f && !cell.F) row[c] = `=${cell.f}`;
      else if (cell.t === 'n' || cell.t === 'b') row[c] = cell.v as number | boolean;
      else if (cell.t === 'e') row[c] = cell.w ?? '#N/A';
      else if (cell.t === 's' && cell.v !== undefined && cell.v !== '') row[c] = protectText(String(cell.v));
      if (typeof cell.z === 'string' && !/^general$/i.test(cell.z)) style.numFmt = cell.z;
      const fill = cell.s as { patternType?: string; fgColor?: { rgb?: string } } | undefined;
      if (fill?.patternType === 'solid' && fill.fgColor?.rgb) {
        style.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: `FF${fill.fgColor.rgb.slice(-6)}` } };
      }
      if (Object.keys(style).length) cm.style = style;
      const note = cell.c?.map((x) => x.t).filter(Boolean).join('\n');
      if (note) cm.note = note;
      if (cell.l?.Target) cm.link = cell.l.Target;
      if (Object.keys(cm).length) meta.cells.set(cellKey(r, c), cm);
    }
    for (let r = 0; r < cells.length; r++) {
      const row = (cells[r] ??= []);
      for (let c = 0; c < row.length; c++) row[c] ??= null;
    }
    meta.merges = (ws['!merges'] ?? []).map(({ s, e }) => ({ r1: s.r, c1: s.c, r2: e.r, c2: e.c }));
    ws['!cols']?.forEach((col, i) => {
      const w = col?.width ?? col?.wch;
      if (w) meta.colWidths.set(i, w);
    });
    ws['!rows']?.forEach((row, i) => {
      if (row?.hpt) meta.rowHeights.set(i, row.hpt);
      if (row?.hidden) (meta.hiddenRows ??= new Set()).add(i);
    });
    const filter = ws['!autofilter']?.ref;
    if (filter) {
      const { s, e } = XLSX.utils.decode_range(filter);
      meta.autoFilter = { r1: s.r, c1: s.c, r2: e.r, c2: e.c };
    }
    return [{ name, cells, meta }];
  });
  const names = (book.Workbook?.Names ?? [])
    .filter((n) => n.Sheet === undefined && !n.Name.startsWith('_xlnm') && /!/.test(n.Ref))
    .map((n) => ({ name: n.Name, ref: n.Ref }));
  return { sheets, names, macros: Boolean(book.vbaraw) };
}
