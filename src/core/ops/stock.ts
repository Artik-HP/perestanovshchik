import { z } from 'zod';
import { t } from '../i18n';
import { OpError } from '../errors';
import type { Workbook } from '../workbook';
import { cellKey } from '../address';
import { isDateFormat } from '../format';
import { zColumn, zSheet } from './common';
import { defineOp } from './types';
import { zStock, type Stock } from '../stock-schema';

// Все расчёты ведём в минимальных единицах. Непредставимое количество не округляем молча.
export function distribute(source: unknown, target: unknown, config: Stock, key: string) {
  const factor = 10 ** config.precision;
  function units(input: unknown): number {
    const x = typeof input === 'string' && /^\d+([.,]\d+)?$/.test(input.trim()) ? Number(input.replace(',', '.')) : input;
    if (typeof x !== 'number' || x < 0) throw new OpError('stockInvalid', { key });
    const n = Math.round(x * factor);
    if (!Number.isSafeInteger(n) || Math.abs(x * factor - n) > 1e-7 || n / factor !== x) throw new OpError('stockInvalid', { key });
    return n;
  }
  const a = units(source ?? 0);
  const b = units(target ?? 0);
  const minimum = units(config.reserve);
  const available = Math.max(0, a - minimum);
  const requested = units(config.amount);
  if ((config.mode === 'fixed' || config.mode === 'topUp') && !requested) throw new OpError('stockInvalid', { key });
  let amount = requested;
  if (config.mode === 'topUp') amount = Math.max(0, requested - b);
  if (config.mode === 'surplus') amount = available;
  if (config.mode === 'balance') amount = Math.min(available, Math.max(0, Math.floor((a - b) / 2)));
  if (config.below !== undefined && b >= units(config.below)) amount = 0;
  if (amount > available) throw new OpError('stockShort', { key, available: available / factor, need: amount / factor });
  if (!Number.isSafeInteger(a + b) || !Number.isSafeInteger(b + amount)) throw new OpError('stockInvalid', { key });
  const after = (a - amount) / factor;
  const received = (b + amount) / factor;
  if (units(after) + units(received) !== a + b) throw new OpError('stockInvalid', { key });
  return { after, received, amount: amount / factor };
}

export interface BalanceCell { row: number; col: number; value: number }
export function writeBalances(wb: Workbook, sheet: number, cells: BalanceCell[]) {
  if (cells.length) wb.mutate(() => {
    for (const c of cells) wb.hf.setCellContents({ sheet, row: c.row, col: c.col }, c.value);
  });
}

export const debitStock = defineOp({
  name: 'debitStock', title: t('op.stock.title'), description: t('op.stock.desc'),
  schema: z.object({ sheet: zSheet, cells: z.array(z.object({
    row: z.number().int().nonnegative(), col: z.number().int().nonnegative(), value: z.number().nonnegative(),
  })) }),
  check(wb, p) { wb.sheetId(p.sheet); },
  apply(wb, p) {
    writeBalances(wb, wb.sheetId(p.sheet), p.cells);
    return { description: t('stock.debit', { n: p.cells.length }), notes: [], overwritten: 0 };
  },
});

export function stockValue(wb: Workbook, sheet: number, row: number, col: number) {
  const meta = wb.meta.get(sheet)!;
  const raw = wb.raw(sheet, row, col);
  const fmt = meta.cells.get(cellKey(row, col))?.style?.numFmt;
  if ((typeof raw === 'string' && raw.startsWith('=')) || isDateFormat(typeof fmt === 'string' ? fmt : undefined) ||
      meta.merges.some((m) => row >= m.r1 && row <= m.r2 && col >= m.c1 && col <= m.c2)) {
    throw new OpError('stockProtected', { row: row + 1 });
  }
  return wb.value(sheet, row, col);
}

/** Остатки в столбцах одной строки либо в группах строк одного листа. Порядок назначений задаёт приоритет. */
export const redistributeStock = defineOp({
  name: 'redistributeStock', title: t('op.stock.title'), description: t('op.stock.desc'),
  schema: z.object({
    sheet: zSheet, from: zColumn, targets: z.array(zColumn).min(1), stock: zStock,
    storeColumn: zColumn.optional(), quantity: zColumn.optional(), keys: z.array(zColumn).min(1).optional(),
  }),
  check(wb, p) {
    wb.sheetId(p.sheet);
    if (p.storeColumn && (!p.quantity || !p.keys)) throw new OpError('stockFields');
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const first = wb.hasHeader(sheet) ? 1 : 0;
    const { rows } = wb.size(sheet);
    const resolve = (ref: string) => wb.resolveColumn(sheet, ref);
    const writes: BalanceCell[] = [];
    let count = 0;
    const shift = (row: number, col: number, targets: { row: number; col: number }[]) => {
      const before = stockValue(wb, sheet, row, col);
      if (before === null || before === '') return;
      let remaining: unknown = before;
      let changed = false;
      for (const dest of targets) {
        const other = stockValue(wb, sheet, dest.row, dest.col);
        const delta = distribute(remaining, other, p.stock, String(row + 1));
        if (!delta.amount) continue;
        writes.push({ ...dest, value: delta.received });
        remaining = delta.after;
        changed = true;
        count++;
      }
      if (changed) writes.push({ row, col, value: remaining as number });
    };
    if (p.storeColumn) {
      const store = resolve(p.storeColumn);
      const qty = resolve(p.quantity!);
      const keys = p.keys!.map(resolve);
      const unitCols = wb.headers(sheet).flatMap((name,c)=>/^(ед\.?\s*изм\.?|единица( измерения)?|од\.?\s*вим\.?|одиниця|unit|размер|розмір|size|цвет|колір|color)$/i.test(name.trim()) ? [c] : []);
      for (const col of unitCols) if (!keys.includes(col)) keys.push(col);
      const normalize = (s: unknown) => String(s ?? '').toLowerCase().trim().replace(/^т(?=\d)/, 't'); // i18n-ok
      const shops = [p.from, ...p.targets].map(normalize);
      if (new Set(shops).size !== shops.length || keys.includes(qty) || qty === store) throw new OpError('stockFields');
      const groups = new Map<string, Map<string, number>>();
      for (let r = first; r < rows; r++) {
        const shop = normalize(wb.value(sheet, r, store));
        if (!shops.includes(shop)) continue;
        const parts = keys.map((k) => String(wb.value(sheet, r, k) ?? '').trim().toLowerCase());
        if (!parts.every(Boolean)) continue;
        const key = JSON.stringify(parts);
        const group = groups.get(key) ?? new Map<string, number>();
        if (group.has(shop)) throw new OpError('stockDuplicate', { key: parts.join(' / ') });
        group.set(shop, r);
        groups.set(key, group);
      }
      for (const group of groups.values()) {
        const source = group.get(shops[0]);
        if (source !== undefined) shift(source, qty, shops.slice(1).filter((s) => group.has(s)).map((s) => ({ row: group.get(s)!, col: qty })));
      }
    } else {
      const source = resolve(p.from);
      const targets = p.targets.map(resolve);
      if (new Set([source, ...targets]).size !== targets.length + 1) throw new OpError('stockFields');
      for (let row = first; row < rows; row++) shift(row, source, targets.map((col) => ({ row, col })));
    }
    writeBalances(wb, sheet, writes);
    return { description: t('stock.done', { n: count }), notes: [], overwritten: 0 };
  },
});
