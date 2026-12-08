// Операции над диапазонами: перенос, обмен, транспонирование, копирование, а также порядок листов.
import { z } from 'zod';
import { parseSheetRange, rectsIntersect, rectToA1, type Rect } from '../address';
import { OpError } from '../errors';
import { t } from '../i18n';
import { copyCells, relocate } from '../relocate';
import type { Workbook } from '../workbook';
import { checkInSheet, parseRangeArg, zCell, zRange } from './common';
import { defineOp, type MergePolicy } from './types';

function fullName(wb: Workbook, sheet: number, rect: Rect): string {
  return wb.order.length > 1 ? `${wb.sheetName(sheet)}!${rectToA1(rect)}` : rectToA1(rect);
}

/** Объединённые ячейки, разрезанные прямоугольником: расширяем его или сообщаем об ошибке. */
function expandForMerges(wb: Workbook, sheet: number, rect: Rect, policy: MergePolicy, notes: string[]): Rect {
  let r = { ...rect };
  for (;;) {
    const cut = wb.meta
      .get(sheet)!
      .merges.find(
        (m) => rectsIntersect(m, r) && !(m.r1 >= r.r1 && m.r2 <= r.r2 && m.c1 >= r.c1 && m.c2 <= r.c2),
      );
    if (!cut) return r;
    const range = rectToA1(cut);
    if (policy === 'ask') {
      throw new OpError('mergeSplit', { range }, [
        { label: t('merge.option.unmerge'), value: 'unmerge' },
        { label: t('merge.option.expand'), value: 'expand' },
        { label: t('merge.option.cancel'), value: 'cancel' },
      ]);
    }
    if (policy === 'unmerge') {
      const m = wb.metaW(sheet);
      m.merges = m.merges.filter((x) => x !== cut);
      notes.push(t('report.mergeUnmerged', { range }));
    } else {
      r = { r1: Math.min(r.r1, cut.r1), c1: Math.min(r.c1, cut.c1), r2: Math.max(r.r2, cut.r2), c2: Math.max(r.c2, cut.c2) };
      notes.push(t('report.mergeExpanded', { range }));
    }
  }
}

function destCell(wb: Workbook, text: string, defaultSheet: string) {
  const p = parseSheetRange(text);
  if (!p) throw new OpError('badRange', { text });
  return { sheet: wb.sheetId(p.sheet ?? defaultSheet), row: p.rect.r1, col: p.rect.c1 };
}

// ───────────────────────── moveRange ─────────────────────────

export const moveRange = defineOp({
  name: 'moveRange',
  title: t('op.moveRange.title'),
  description: t('op.moveRange.desc'),
  schema: z.object({
    from: zRange,
    to: zCell,
    mode: z
      .enum(['replace', 'shiftDown', 'shiftRight'])
      .default('replace')
      .describe(t('schema.mode')),
  }),
  check(wb, p) {
    const src = parseRangeArg(wb, p.from);
    const dst = destCell(wb, p.to, wb.sheetName(src.sheet));
    checkInSheet(src.rect);
    checkInSheet({
      r1: dst.row,
      c1: dst.col,
      r2: dst.row + src.rect.r2 - src.rect.r1,
      c2: dst.col + src.rect.c2 - src.rect.c1,
    });
  },
  apply(wb, p, ctx) {
    const notes: string[] = [];
    const src = parseRangeArg(wb, p.from);
    const rect = expandForMerges(wb, src.sheet, src.rect, ctx.mergePolicy, notes);
    const dst = destCell(wb, p.to, wb.sheetName(src.sheet));
    const mode = p.mode ?? 'replace';
    if (mode !== 'replace') {
      const to = insertShifted(wb, { sheet: src.sheet, rect }, dst, mode === 'shiftDown' ? 'row' : 'col');
      return {
        description: t('op.moveRange.doneShift', {
          from: fullName(wb, src.sheet, rect),
          to: fullName(wb, dst.sheet, to),
          dir: t(mode === 'shiftDown' ? 'shift.down' : 'shift.right'),
        }),
        overwritten: 0,
        notes,
      };
    }
    const dr = dst.row - rect.r1;
    const dc = dst.col - rect.c1;
    const to = { r1: dst.row, c1: dst.col, r2: rect.r2 + dr, c2: rect.c2 + dc };
    const { overwritten } = relocate(wb, {
      sources: [{ sheet: src.sheet, rect }],
      map: (x) => ({ sheet: dst.sheet, row: x.row + dr, col: x.col + dc }),
    });
    return {
      description: t('op.moveRange.done', { from: fullName(wb, src.sheet, rect), to: fullName(wb, dst.sheet, to) }),
      overwritten,
      notes,
    };
  },
});

/**
 * «Вставить вырезанные ячейки» (Shift+перетаскивание): блок убирается из старого места, ячейки под ним
 * (или справа) смыкаются, а в новом месте ячейки раздвигаются. Данные не затираются.
 * axis — ось сдвига: 'row' = сдвиг вниз, 'col' = сдвиг вправо.
 */
function insertShifted(
  wb: Workbook,
  src: { sheet: number; rect: Rect },
  dst: { sheet: number; row: number; col: number },
  axis: 'row' | 'col',
): Rect {
  // Работаем в координатах (m — вдоль сдвига, x — поперёк), чтобы не писать код дважды.
  const M = (r: number, c: number) => (axis === 'row' ? r : c);
  const X = (r: number, c: number) => (axis === 'row' ? c : r);
  const toRC = (m: number, x: number) => (axis === 'row' ? { row: m, col: x } : { row: x, col: m });
  const rectOf = (m1: number, m2: number, x1: number, x2: number): Rect =>
    axis === 'row' ? { r1: m1, r2: m2, c1: x1, c2: x2 } : { r1: x1, r2: x2, c1: m1, c2: m2 };
  const lastM = (sheet: number) => {
    const s = wb.size(sheet);
    return (axis === 'row' ? s.rows : s.cols) - 1;
  };

  const { r1, c1, r2, c2 } = src.rect;
  const m1 = M(r1, c1);
  const m2 = M(r2, c2);
  const x1 = X(r1, c1);
  const x2 = X(r2, c2);
  const len = m2 - m1 + 1;
  const dm = M(dst.row, dst.col);
  const dx = X(dst.row, dst.col);
  const bx2 = dx + (x2 - x1);
  const overlapX = dx <= x2 && bx2 >= x1;
  // Место вставки задано в координатах «до изъятия»: если блок уходит вниз в тех же столбцах, поправка на его высоту.
  const R = dst.sheet === src.sheet && overlapX && dm > m2 ? dm - len : dm;

  const inSrc = (sheet: number, m: number, x: number) => sheet === src.sheet && m >= m1 && m <= m2 && x >= x1 && x <= x2;
  const sources = [src];
  if (lastM(src.sheet) > m2) sources.push({ sheet: src.sheet, rect: rectOf(m2 + 1, lastM(src.sheet), x1, x2) });
  if (lastM(dst.sheet) >= R) sources.push({ sheet: dst.sheet, rect: rectOf(R, lastM(dst.sheet), dx, bx2) });

  relocate(wb, {
    sources,
    map: (p) => {
      let m = M(p.row, p.col);
      const x = X(p.row, p.col);
      if (inSrc(p.sheet, m, x)) return { sheet: dst.sheet, ...toRC(R + (m - m1), dx + (x - x1)) };
      if (p.sheet === src.sheet && x >= x1 && x <= x2 && m > m2) m -= len;
      if (p.sheet === dst.sheet && x >= dx && x <= bx2 && m >= R) m += len;
      return { sheet: p.sheet, ...toRC(m, x) };
    },
  });
  return rectOf(R, R + len - 1, dx, bx2);
}

// ───────────────────────── swapRanges ─────────────────────────

export const swapRanges = defineOp({
  name: 'swapRanges',
  title: t('op.swapRanges.title'),
  description: t('op.swapRanges.desc'),
  schema: z.object({ a: zRange, b: zRange }),
  check(wb, p) {
    const a = parseRangeArg(wb, p.a);
    const b = parseRangeArg(wb, p.b, wb.sheetName(a.sheet));
    const sameSize = a.rect.r2 - a.rect.r1 === b.rect.r2 - b.rect.r1 && a.rect.c2 - a.rect.c1 === b.rect.c2 - b.rect.c1;
    if (!sameSize) throw new OpError('sizeMismatch', { a: p.a, b: p.b });
    if (a.sheet === b.sheet && rectsIntersect(a.rect, b.rect)) throw new OpError('rangesOverlap', { a: p.a, b: p.b });
  },
  apply(wb, p, ctx) {
    const notes: string[] = [];
    const a = parseRangeArg(wb, p.a);
    const b = parseRangeArg(wb, p.b, wb.sheetName(a.sheet));
    // Для обмена расширение недопустимо (размеры перестанут совпадать) — только проверка.
    expandForMerges(wb, a.sheet, a.rect, ctx.mergePolicy === 'expand' ? 'ask' : ctx.mergePolicy, notes);
    expandForMerges(wb, b.sheet, b.rect, ctx.mergePolicy === 'expand' ? 'ask' : ctx.mergePolicy, notes);
    const dr = b.rect.r1 - a.rect.r1;
    const dc = b.rect.c1 - a.rect.c1;
    const inA = (s: number, r: number, c: number) =>
      s === a.sheet && r >= a.rect.r1 && r <= a.rect.r2 && c >= a.rect.c1 && c <= a.rect.c2;
    relocate(wb, {
      sources: [a, b],
      map: (x) =>
        inA(x.sheet, x.row, x.col)
          ? { sheet: b.sheet, row: x.row + dr, col: x.col + dc }
          : { sheet: a.sheet, row: x.row - dr, col: x.col - dc },
    });
    return {
      description: t('op.swapRanges.done', { a: fullName(wb, a.sheet, a.rect), b: fullName(wb, b.sheet, b.rect) }),
      overwritten: 0,
      notes,
    };
  },
});

// ───────────────────────── transpose ─────────────────────────

export const transpose = defineOp({
  name: 'transpose',
  title: t('op.transpose.title'),
  description: t('op.transpose.desc'),
  schema: z.object({
    range: zRange,
    to: zCell.optional().describe(t('schema.transposeTo')),
  }),
  check(wb, p) {
    const src = parseRangeArg(wb, p.range);
    const bad = wb.meta.get(src.sheet)!.merges.find((m) => rectsIntersect(m, src.rect));
    if (bad) throw new OpError('mergeInRange', { range: rectToA1(bad) });
  },
  apply(wb, p) {
    const src = parseRangeArg(wb, p.range);
    const dst = p.to
      ? destCell(wb, p.to, wb.sheetName(src.sheet))
      : { sheet: src.sheet, row: src.rect.r1, col: src.rect.c1 };
    const { r1, c1, r2, c2 } = src.rect;
    const to = { r1: dst.row, c1: dst.col, r2: dst.row + (c2 - c1), c2: dst.col + (r2 - r1) };
    checkInSheet(to);
    const { overwritten } = relocate(wb, {
      sources: [src],
      map: (x) => ({ sheet: dst.sheet, row: dst.row + (x.col - c1), col: dst.col + (x.row - r1) }),
    });
    return {
      description: t('op.transpose.done', { range: fullName(wb, src.sheet, src.rect), to: fullName(wb, dst.sheet, to) }),
      overwritten,
      notes: [],
    };
  },
});

// ───────────────────────── copyRange ─────────────────────────

export const copyRange = defineOp({
  name: 'copyRange',
  title: t('op.copyRange.title'),
  description: t('op.copyRange.desc'),
  schema: z.object({ from: zRange, to: zCell }),
  check(wb, p) {
    const src = parseRangeArg(wb, p.from);
    destCell(wb, p.to, wb.sheetName(src.sheet));
    checkInSheet(src.rect);
  },
  apply(wb, p) {
    const src = parseRangeArg(wb, p.from);
    const dst = destCell(wb, p.to, wb.sheetName(src.sheet));
    const { overwritten } = copyCells(wb, src, dst);
    const to = {
      r1: dst.row,
      c1: dst.col,
      r2: dst.row + src.rect.r2 - src.rect.r1,
      c2: dst.col + src.rect.c2 - src.rect.c1,
    };
    return {
      description: t('op.copyRange.done', { from: fullName(wb, src.sheet, src.rect), to: fullName(wb, dst.sheet, to) }),
      overwritten,
      notes: [],
    };
  },
});

// ───────────────────────── moveSheet ─────────────────────────

export const moveSheet = defineOp({
  name: 'moveSheet',
  title: t('op.moveSheet.title'),
  description: t('op.moveSheet.desc'),
  schema: z.object({
    sheet: z.string().min(1).describe(t('schema.sheetName')),
    position: z.number().int().min(1).describe(t('schema.sheetPosition')),
  }),
  check(wb, p) {
    wb.sheetId(p.sheet);
    if (p.position > wb.order.length) throw new OpError('positionOutOfRange', { pos: p.position, max: wb.order.length });
  },
  apply(wb, p) {
    const id = wb.sheetId(p.sheet);
    wb.metaW(id); // снимок порядка делается в начале транзакции
    const order = wb.order.filter((x) => x !== id);
    order.splice(p.position - 1, 0, id);
    wb.order = order;
    return { description: t('op.moveSheet.done', { sheet: wb.sheetName(id), pos: p.position }), overwritten: 0, notes: [] };
  },
});
