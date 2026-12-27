// Общая часть читателей, где ячейки приходят текстом (HTML, Word, PDF, табличный документ 1С):
// «1 234,50» → число с тем же видом, «05.03.2026» → дата, штрихкоды и артикулы с нулём — текст.
import type { RawCellContent } from 'hyperformula';
import { cellKey, type Rect } from '../address';
import { emptyMeta, type SheetMeta } from '../meta';
import type { SheetInput } from '../workbook';
import { protectText } from '../text';
import { convertValue, numFmtOf } from './csv';

export class TextGrid {
  readonly meta: SheetMeta;
  private readonly cells: RawCellContent[][] = [];
  private readonly texts: { r: number; c: number; text: string }[] = [];

  private readonly byRow = new Map<number, Rect[]>();

  constructor(readonly name: string) {
    this.meta = emptyMeta(name);
  }

  text(r: number, c: number, text: string): void {
    const s = text.replace(/[\u00a0\u202f\u2009]/g, ' ').replace(/\r\n?/g, '\n').trim();
    if (s) this.texts.push({ r, c, text: s });
  }

  value(r: number, c: number, v: number | boolean): void {
    (this.cells[r] ??= [])[c] = v;
  }

  style(r: number, c: number, style: Record<string, unknown>): void {
    const key = cellKey(r, c);
    const cm = this.meta.cells.get(key) ?? {};
    cm.style = { ...cm.style, ...style };
    this.meta.cells.set(key, cm);
  }

  merge(rect: Rect): void {
    if (rect.r1 === rect.r2 && rect.c1 === rect.c2) return;
    // Поиск по строкам, а не по всем объединениям: в отчётах 1С их бывает по нескольку на каждую строку.
    for (let r = rect.r1; r <= rect.r2; r++) if (this.byRow.get(r)?.some((m) => m.c1 <= rect.c2 && rect.c1 <= m.c2)) return;
    for (let r = rect.r1; r <= rect.r2; r++) {
      const list = this.byRow.get(r);
      if (list) list.push(rect);
      else this.byRow.set(r, [rect]);
    }
    this.meta.merges.push(rect);
  }

  finish(): SheetInput {
    // «12.10» — число, только если в документе не пишут дробную часть через запятую. Иначе это артикул.
    const comma = this.texts.some((x) => /^-?[\d ]+,\d+$/.test(x.text));
    for (const { r, c, text } of this.texts) {
      const row = (this.cells[r] ??= []);
      if (/^\d{12,}$/.test(text) || (comma && /^-?\d+\.\d+$/.test(text))) {
        row[c] = protectText(text);
        continue;
      }
      const { value, date } = convertValue(text, '\t');
      row[c] = typeof value === 'string' && !value.startsWith("'") ? protectText(value) : value;
      if (this.meta.cells.get(cellKey(r, c))?.style?.numFmt) continue;
      const numFmt = date ? 'dd.mm.yyyy' : typeof value === 'number' ? numFmtOf(text) : undefined;
      if (numFmt) this.style(r, c, { numFmt });
    }
    for (let r = 0; r < this.cells.length; r++) {
      const row = (this.cells[r] ??= []);
      for (let c = 0; c < row.length; c++) row[c] ??= null;
    }
    return { name: this.name, cells: this.cells, meta: this.meta };
  }

  get empty(): boolean {
    return this.texts.length === 0 && this.cells.length === 0;
  }
}
