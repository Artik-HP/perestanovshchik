// Перенос данных между файлами («Два файла рядом», лист в другой файл, «в новый файл»).
//
// У каждого файла своя книга HyperFormula и своя история, поэтому перенос — это две операции:
// «вставить» в файле-получателе и «изъять» в файле-источнике. Сервис связывает их в историях,
// и одно Ctrl+Z отменяет обе (см. CoreService.undo).
//
// Ссылки между файлами HyperFormula не поддерживает, поэтому формулы переносятся так:
//  • ссылки внутри переносимого блока переписываются на новое место (как при перемещении в Excel);
//  • формула со ссылкой за пределы блока (другие ячейки, другие листы, имена) заменяется своим
//    значением — число таких формул попадает в отчёт.
import { z } from 'zod';
import type { RawCellContent } from 'hyperformula';
import { colToLetters, parseKey, rectToA1, type Rect } from './address';
import { OpError } from './errors';
import { formatRef, rewriteRefs } from './formula-refs';
import { t } from './i18n';
import { remapAxis, type CellMeta, type RectItem } from './meta';
import { removeAxisItems, rowsLabel } from './ops/common';
import { defineOp } from './ops/types';
import { protectText } from './text';
import { isEmptyContent, type Workbook } from './workbook';

export type ClipKind = 'rows' | 'cols' | 'range' | 'sheet';

/** Содержимое, готовое к вставке: координаты — от левого верхнего угла блока. */
export interface Clip {
  kind: ClipKind;
  /** Имя листа-источника (для переноса листа — имя нового листа). */
  sheetName: string;
  rows: number;
  cols: number;
  cells: RawCellContent[][];
  meta: [number, number, CellMeta][];
  merges: Rect[];
  rowHeights: [number, number][];
  colWidths: [number, number][];
  validations: RectItem[];
  condFormats: RectItem[];
  autoFilter?: Rect;
  frozen?: { rows: number; cols: number };
  /** Сколько формул заменено значениями (ссылались за пределы блока). */
  valued: number;
}

/** Ссылки на целые строки или столбцы (A:A, 2:5) — их место в другом файле не определить. */
const WHOLE_AXIS_RE = /(^|[^\wА-Яа-яЁё$.])(\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d+:\$?\d+)(?![\wА-Яа-яЁё(])/;

/**
 * Собирает блок из ячеек srcRows × srcCols листа sheet. Формулы переписываются так, будто блок
 * встанет левым верхним углом в (row0, col0) листа-получателя.
 */
export function buildClip(
  wb: Workbook,
  sheet: number,
  kind: ClipKind,
  srcRows: number[],
  srcCols: number[],
  row0: number,
  col0: number,
  /** Перенос внутри той же книги: ссылки за пределы блока остаются ссылками (с именем листа). */
  sameBook = false,
): Clip {
  const rowsSorted = [...new Set(srcRows)].sort((a, b) => a - b);
  const colsSorted = [...new Set(srcCols)].sort((a, b) => a - b);
  const rowIdx = new Map(rowsSorted.map((r, i) => [r, i]));
  const colIdx = new Map(colsSorted.map((c, i) => [c, i]));
  const own = wb.sheetName(sheet).toLowerCase();
  const names = wb.hf.listNamedExpressions().map((n) => n.toLowerCase());
  const m = wb.meta.get(sheet)!;
  let valued = 0;

  /** Прямоугольник ссылки → его место в блоке, если он целиком внутри и не «рассыпается». */
  const mapRect = (r: Rect): Rect | null => {
    const ri1 = rowIdx.get(r.r1);
    const ri2 = rowIdx.get(r.r2);
    const ci1 = colIdx.get(r.c1);
    const ci2 = colIdx.get(r.c2);
    if (ri1 === undefined || ri2 === undefined || ci1 === undefined || ci2 === undefined) return null;
    // Индексы отсортированы и различны, поэтому равенство длин означает «все строки между — в блоке».
    if (ri2 - ri1 !== r.r2 - r.r1 || ci2 - ci1 !== r.c2 - r.c1) return null;
    return { r1: row0 + ri1, c1: col0 + ci1, r2: row0 + ri2, c2: col0 + ci2 };
  };

  const rewrite = (f: string): string | null => {
    if (WHOLE_AXIS_RE.test(f)) return null;
    if (sameBook) {
      return rewriteRefs(f, (ref) => {
        const inBlock = ref.sheet === undefined || ref.sheet.toLowerCase() === own ? mapRect(ref.rect) : null;
        if (inBlock) return formatRef({ rect: inBlock, abs: ref.abs, isRange: ref.isRange });
        return formatRef({ rect: ref.rect, abs: ref.abs, isRange: ref.isRange }, ref.sheet ?? wb.sheetName(sheet));
      });
    }
    if (names.length && names.some((n) => new RegExp(`(^|[^\\wА-Яа-яЁё.])${escapeRe(n)}(?![\\wА-Яа-яЁё(])`, 'i').test(f))) return null;  // i18n-ok: регулярное выражение
    let ok = true;
    const out = rewriteRefs(f, (ref) => {
      if (ref.sheet !== undefined && ref.sheet.toLowerCase() !== own) {
        ok = false;
        return null;
      }
      const nr = mapRect(ref.rect);
      if (!nr) {
        ok = false;
        return null;
      }
      return formatRef({ rect: nr, abs: ref.abs, isRange: ref.isRange });
    });
    return ok ? out : null;
  };

  const cells: RawCellContent[][] = rowsSorted.map((r) =>
    colsSorted.map((c) => {
      const raw = wb.hf.getCellSerialized({ sheet, row: r, col: c });
      if (typeof raw !== 'string' || !raw.startsWith('=')) return isEmptyContent(raw) ? null : raw;
      const nf = rewrite(raw);
      if (nf !== null) return nf;
      valued++;
      return valueContent(wb.value(sheet, r, c));
    }),
  );

  const meta: [number, number, CellMeta][] = [];
  for (const [k, cm] of m.cells) {
    const [r, c] = parseKey(k);
    const ri = rowIdx.get(r);
    const ci = colIdx.get(c);
    if (ri !== undefined && ci !== undefined) meta.push([ri, ci, structuredClone(cm)]);
  }
  const rel = (r: Rect | null): Rect | null => r && { r1: r.r1 - row0, c1: r.c1 - col0, r2: r.r2 - row0, c2: r.c2 - col0 };
  const items = (list: RectItem[]) =>
    list.flatMap((it) => {
      const r = rel(mapRect(it.rect));
      return r ? [{ rect: r, data: structuredClone(it.data) }] : [];
    });

  return {
    kind,
    sheetName: wb.sheetName(sheet),
    rows: rowsSorted.length,
    cols: colsSorted.length,
    cells,
    meta,
    merges: m.merges.map((r) => rel(mapRect(r))).filter((r): r is Rect => r !== null),
    rowHeights: [...m.rowHeights].flatMap(([r, h]) => (rowIdx.has(r) ? [[rowIdx.get(r)!, h] as [number, number]] : [])),
    colWidths: [...m.colWidths].flatMap(([c, w]) => (colIdx.has(c) ? [[colIdx.get(c)!, w] as [number, number]] : [])),
    validations: items(m.validations),
    condFormats: items(m.condFormats),
    autoFilter: kind === 'sheet' && m.autoFilter ? { ...m.autoFilter } : undefined,
    frozen: kind === 'sheet' && m.frozen ? { ...m.frozen } : undefined,
    valued,
  };
}

const escapeRe = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

function valueContent(v: unknown): RawCellContent {
  if (v === null || v === undefined) return null;
  if (typeof v === 'number' || typeof v === 'boolean') return v;
  if (typeof v === 'string') return protectText(v);
  if (typeof v === 'object' && 'value' in v) return String((v as { value: unknown }).value); // ошибка: «#ДЕЛ/0!»
  return String(v);
}

/** Сколько формул файла (вне блока) ссылаются на ячейки блока — после изъятия они сломаются. */
export function countDependents(wb: Workbook, sheet: number, rows: number[], cols: number[]): number {
  const rowSet = new Set(rows);
  const colSet = new Set(cols);
  const name = wb.sheetName(sheet).toLowerCase();
  let n = 0;
  for (const host of wb.order) {
    const formulas = wb.hf.getSheetFormulas(host);
    const sameSheet = host === sheet;
    formulas.forEach((line, r) =>
      line?.forEach((f, c) => {
        if (!f || (sameSheet && rowSet.has(r) && colSet.has(c))) return;
        let hit = false;
        rewriteRefs(f, (ref) => {
          const target = ref.sheet === undefined ? (sameSheet ? name : null) : ref.sheet.toLowerCase();
          if (target !== name) return null;
          for (let i = ref.rect.r1; i <= ref.rect.r2 && !hit; i++) {
            if (!rowSet.has(i)) continue;
            for (let j = ref.rect.c1; j <= ref.rect.c2; j++) {
              if (colSet.has(j)) {
                hit = true;
                break;
              }
            }
          }
          return null;
        });
        if (hit) n++;
      }),
    );
  }
  return n;
}

// ───────── внутренние операции (не в каталоге: их вызывает только сервис) ─────────

const zClip = z.custom<Clip>((v) => typeof v === 'object' && v !== null && 'cells' in v);

/** Свободное имя листа: «Лист1», «Лист1 (2)», «Лист1 (3)»… */
export function freeSheetName(wb: Workbook, name: string): string {
  const taken = new Set(wb.sheetNames().map((n) => n.toLowerCase()));
  if (!taken.has(name.toLowerCase())) return name;
  for (let i = 2; ; i++) {
    const cand = `${name.slice(0, 31 - ` (${i})`.length)} (${i})`;
    if (!taken.has(cand.toLowerCase())) return cand;
  }
}

function putMeta(wb: Workbook, sheet: number, clip: Clip, row0: number, col0: number): void {
  const m = wb.metaW(sheet);
  const sh = (r: Rect): Rect => ({ r1: r.r1 + row0, c1: r.c1 + col0, r2: r.r2 + row0, c2: r.c2 + col0 });
  for (const [r, c, cm] of clip.meta) m.cells.set(`${r + row0}:${c + col0}`, structuredClone(cm));
  m.merges.push(...clip.merges.map(sh));
  m.validations.push(...clip.validations.map((it) => ({ rect: sh(it.rect), data: structuredClone(it.data) })));
  m.condFormats.push(...clip.condFormats.map((it) => ({ rect: sh(it.rect), data: structuredClone(it.data) })));
  if (clip.kind !== 'cols') for (const [r, h] of clip.rowHeights) m.rowHeights.set(r + row0, h);
  if (clip.kind !== 'rows') for (const [c, w] of clip.colWidths) m.colWidths.set(c + col0, w);
}

function clipNotes(clip: Clip): string[] {
  return clip.valued > 0 ? [t('transfer.valued', { n: clip.valued })] : [];
}

/** Вставка блока из другого файла. */
export const pasteClip = defineOp({
  name: 'pasteClip',
  title: t('op.pasteClip.title'),
  description: t('op.pasteClip.desc'),
  schema: z.object({
    sheet: z.string().optional(),
    mode: z.enum(['insertRows', 'insertCols', 'cells', 'newSheet']),
    row: z.number().int().min(0).default(0),
    col: z.number().int().min(0).default(0),
    clip: zClip,
    /** «А.xlsx», лист «Лист1» — для отчёта. */
    from: z.string(),
  }),
  check(wb, p) {
    if (p.mode !== 'newSheet') wb.sheetId(p.sheet);
  },
  apply(wb, p) {
    const { clip } = p;
    const notes = clipNotes(clip);
    if (p.mode === 'newSheet') {
      const name = freeSheetName(wb, clip.sheetName);
      const id = wb.addSheet(name);
      wb.mutate(() => wb.hf.setSheetContent(id, clip.cells));
      putMeta(wb, id, clip, 0, 0);
      const m = wb.metaW(id);
      m.autoFilter = clip.autoFilter;
      m.frozen = clip.frozen;
      return { description: t('transfer.sheetIn', { sheet: name, from: p.from }), overwritten: 0, notes };
    }
    const sheet = wb.sheetId(p.sheet);
    const size = wb.size(sheet);
    if (p.mode === 'insertRows') {
      const at = Math.min(p.row, size.rows);
      wb.mutate(() => wb.hf.addRows(sheet, [at, clip.rows]));
      remapAxis(wb.metaW(sheet), 'row', (i) => (i >= at ? i + clip.rows : i));
      wb.mutate(() => wb.hf.setCellContents({ sheet, row: at, col: 0 }, clip.cells));
      putMeta(wb, sheet, clip, at, 0);
      const where = at >= size.rows ? t('where.end') : t('where.before', { target: String(at + 1) });
      return { description: t('transfer.rowsIn', { count: clip.rows, from: p.from, where }), overwritten: 0, notes };
    }
    if (p.mode === 'insertCols') {
      const at = Math.min(p.col, size.cols);
      wb.mutate(() => wb.hf.addColumns(sheet, [at, clip.cols]));
      remapAxis(wb.metaW(sheet), 'col', (i) => (i >= at ? i + clip.cols : i));
      wb.mutate(() => wb.hf.setCellContents({ sheet, row: 0, col: at }, clip.cells));
      putMeta(wb, sheet, clip, 0, at);
      const where = at >= size.cols ? t('where.end') : t('where.before', { target: colToLetters(at) });
      return { description: t('transfer.colsIn', { count: clip.cols, from: p.from, where }), overwritten: 0, notes };
    }
    // Ячейки: заменяем содержимое прямоугольника.
    const rect: Rect = { r1: p.row, c1: p.col, r2: p.row + clip.rows - 1, c2: p.col + clip.cols - 1 };
    const m = wb.metaW(sheet);
    const cut = m.merges.find(
      (r) => r.r1 <= rect.r2 && r.r2 >= rect.r1 && r.c1 <= rect.c2 && r.c2 >= rect.c1 && !(r.r1 >= rect.r1 && r.r2 <= rect.r2 && r.c1 >= rect.c1 && r.c2 <= rect.c2),
    );
    if (cut) throw new OpError('mergeInRange', { range: rectToA1(cut) });
    let overwritten = 0;
    for (let r = rect.r1; r <= rect.r2; r++)
      for (let c = rect.c1; c <= rect.c2; c++) if (!isEmptyContent(wb.hf.getCellSerialized({ sheet, row: r, col: c }))) overwritten++;
    const full = Array.from({ length: clip.rows }, (_, r) => Array.from({ length: clip.cols }, (_, c) => clip.cells[r]?.[c] ?? null));
    wb.mutate(() => wb.hf.setCellContents({ sheet, row: rect.r1, col: rect.c1 }, full));
    clearMeta(m, rect);
    putMeta(wb, sheet, clip, rect.r1, rect.c1);
    return {
      description: t('transfer.rangeIn', { range: rectToA1(rect), from: p.from }),
      overwritten,
      notes,
    };
  },
});

function clearMeta(m: ReturnType<Workbook['metaW']>, rect: Rect): void {
  for (const k of [...m.cells.keys()]) {
    const [r, c] = parseKey(k);
    if (r >= rect.r1 && r <= rect.r2 && c >= rect.c1 && c <= rect.c2) m.cells.delete(k);
  }
  m.merges = m.merges.filter((r) => !(r.r1 >= rect.r1 && r.r2 <= rect.r2 && r.c1 >= rect.c1 && r.c2 <= rect.c2));
}

/** Изъятие перенесённого блока из файла-источника. */
export const cutBlock = defineOp({
  name: 'cutBlock',
  title: t('op.cutBlock.title'),
  description: t('op.cutBlock.desc'),
  schema: z.object({
    sheet: z.string().optional(),
    kind: z.enum(['rows', 'cols', 'range', 'sheet']),
    rows: z.array(z.number().int().min(0)).default([]),
    cols: z.array(z.number().int().min(0)).default([]),
    /** «Б.xlsx» — для отчёта. */
    to: z.string(),
    /** Сколько формул файла ссылались на блок — для отчёта. */
    dependents: z.number().int().min(0).default(0),
  }),
  check(wb, p) {
    wb.sheetId(p.sheet);
    if (p.kind === 'sheet' && wb.order.length === 1) throw new OpError('lastSheet');
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const notes = p.dependents > 0 ? [t(p.kind === 'range' ? 'transfer.depsEmpty' : 'transfer.depsRef', { n: p.dependents })] : [];
    if (p.kind === 'sheet') {
      const name = wb.sheetName(sheet);
      wb.metaW(sheet); // снимок метаданных для отмены
      wb.mutate(() => wb.hf.removeSheet(sheet));
      wb.meta.delete(sheet);
      wb.order.splice(wb.order.indexOf(sheet), 1);
      return { description: t('transfer.sheetOut', { sheet: name, to: p.to }), overwritten: 0, notes };
    }
    if (p.kind === 'rows') {
      removeAxisItems(wb, sheet, 'row', p.rows);
      return { description: t('transfer.rowsOut', { rows: rowsLabel([...p.rows].sort((a, b) => a - b)), to: p.to }), overwritten: 0, notes };
    }
    if (p.kind === 'cols') {
      removeAxisItems(wb, sheet, 'col', p.cols);
      const cols = p.cols.map(colToLetters).join(', ');
      return { description: t('transfer.colsOut', { cols, to: p.to }), overwritten: 0, notes };
    }
    const rect: Rect = { r1: Math.min(...p.rows), r2: Math.max(...p.rows), c1: Math.min(...p.cols), c2: Math.max(...p.cols) };
    const empty = Array.from({ length: rect.r2 - rect.r1 + 1 }, () => Array<RawCellContent>(rect.c2 - rect.c1 + 1).fill(null));
    wb.mutate(() => wb.hf.setCellContents({ sheet, row: rect.r1, col: rect.c1 }, empty));
    clearMeta(wb.metaW(sheet), rect);
    return { description: t('transfer.rangeOut', { range: rectToA1(rect), to: p.to }), overwritten: 0, notes };
  },
});
