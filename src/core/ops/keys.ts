// Перенос значений между таблицами по ключу (артикулу, коду, номеру): «из магазина Т1 в магазин Т9 —
// туда, где пустая ячейка». Строки двух таблиц сопоставляются по ключу, а не по номеру строки, поэтому
// порядок строк в таблицах не важен.
//
// Устройство: planKeyTransfer ничего не меняет, а только считает, что и куда переносится; applyKeyPlan
// записывает результат. Так одно и то же ядро обслуживает операцию внутри файла (transferByKey),
// перенос между файлами (importByKey + clearCells, их вызывает сервис), предпросмотр и «Что будет».
import { z } from 'zod';
import type { CellValue } from 'hyperformula';
import { cellKey, colToLetters } from '../address';
import { OpError } from '../errors';
import { q, t } from '../i18n';
import { keySelectiveFields, zColumnSpec, zKeyColumns, type ColumnSpec, type KeyColumns, type SelectiveKeyOptions } from '../key-schema';
import { resolveColumnIn, isEmptyContent, type Workbook } from '../workbook';
import { remapAxis } from '../meta';
import { protectText } from '../text';
import { checkNoRowMerges } from './axis';
import { zColumn, zSheet } from './common';
import { matchCondition, moveMatchedRows } from './condition';
import { defineOp } from './types';

export type Scalar = string | number | boolean;

/** Таблица-источник в виде, пригодном для передачи между файлами (чистые данные, без ссылок на книгу). */
export interface SourceTable {
  /** Как назвать источник в отчёте — вместе с кавычками: «Лист2» или файла «Т1.xlsx», лист «Замовлення». */
  label: string;
  /** Заголовки по столбцам; пустой список — строки заголовков нет. */
  headers: string[];
  cols: number;
  /** Строки данных без заголовков; null — пустая ячейка. */
  rows: (Scalar | null)[][];
  /** Числовые форматы ячеек (даты, деньги) параллельно rows; null — формат не задан. */
  fmts: (string | null)[][];
  /** Номер строки листа (с нуля) для каждой строки данных — чтобы очистить источник. */
  rowIds: number[];
}

export const zSourceTable = z.object({
  label: z.string(),
  headers: z.array(z.string()),
  cols: z.number().int().min(0),
  rows: z.array(z.array(z.union([z.string(), z.number(), z.boolean(), z.null()]))),
  fmts: z.array(z.array(z.string().nullable())),
  rowIds: z.array(z.number().int().min(0)),
});

function scalar(v: CellValue | undefined): Scalar | null {
  if (v === null || v === undefined || v === '') return null;
  if (typeof v === 'object') return null; // ошибка формулы (#ДЕЛ/0!) не переносится
  return v;
}

export function readSourceTable(wb: Workbook, sheet: number, label: string): SourceTable {
  const header = wb.hasHeader(sheet);
  const first = header ? 1 : 0;
  const { rows, cols } = wb.size(sheet);
  const meta = wb.meta.get(sheet)!;
  const out: SourceTable = { label, headers: header ? wb.headers(sheet) : [], cols, rows: [], fmts: [], rowIds: [] };
  for (let r = first; r < rows; r++) {
    const vals: (Scalar | null)[] = [];
    const fmts: (string | null)[] = [];
    for (let c = 0; c < cols; c++) {
      vals.push(scalar(wb.value(sheet, r, c)));
      const f = meta.cells.get(cellKey(r, c))?.style?.numFmt;
      fmts.push(typeof f === 'string' ? f : null);
    }
    out.rows.push(vals);
    out.fmts.push(fmts);
    out.rowIds.push(r);
  }
  return out;
}

/** Ключ для сравнения: без регистра, лишних пробелов, «ё» = «е». Пустая строка — ключа нет. */
export function normKey(v: unknown): string {
  if (v === null || v === undefined) return '';
  return String(v).trim().replace(/\s+/g, ' ').toLowerCase().replace(/ё/g, 'е'); // i18n-ok: «ё» → «е»
}

// ───────────────────────── план переноса ─────────────────────────

export interface KeyOptions extends SelectiveKeyOptions {
  /** Столбец-ключ получателя; не указан — ключ определяется по данным (см. detectKeys). */
  key?: KeyColumns;
  fromKey?: KeyColumns;
  columns?: ColumnSpec[];
  fill: 'empty' | 'all';
  addMissing: boolean;
  skipDuplicates?: boolean;
}

export interface KeyWrite {
  row: number;
  col: number;
  value: Scalar;
  fmt: string | null;
  /** Откуда взято: строка и столбец листа-источника (для «убрать из источника»). */
  from: { row: number; col: number };
}

export interface KeyPlan {
  writes: KeyWrite[];
  /** Строк получателя, в которые что-то записано. */
  rowsTouched: number;
  /** Сколько строк источника нашло пару по ключу. */
  matched: number;
  /** Занятые ячейки получателя, которые не тронуты (режим «только в пустые»). */
  busy: number;
  /** Занятые ячейки, значения в которых заменены (режим «заменять»). */
  replaced: number;
  /** Ключи источника, которых нет в получателе (и которые не добавлены). */
  missing: string[];
  /** Сколько строк добавлено в конец получателя. */
  added: number;
  targetKeys: number[];
  sourceKeys: number[];
  /** Строки источника без одного или нескольких компонентов ключа. */
  blankKeys: number;
  /** Строки источника и получателя с повторным ключом. */
  duplicatesFrom: number;
  duplicatesTo: number;
  skippedDuplicates: number;
  mergedTargets: number;
  filteredRows: number;
  existingRows: number;
  protectedFormulas: number;
  /** Пустые столбцы с формулами в новых строках. */
  missingFormulas: boolean;
  /** Пары столбцов (источник → получатель). */
  pairs: { s: number; t: number }[];
}

/** Название для сравнения заголовков: тот же вид, что у ключей. */
const headerKey = normKey;

/** Подбирает пары столбцов «источник → получатель». */
function columnPairs(twb: Workbook, tsheet: number, src: SourceTable, o: KeyOptions, sourceKeys: number[], targetKeys: number[]): { s: number; t: number }[] {
  const tHeaders = twb.hasHeader(tsheet) ? twb.headers(tsheet) : [];
  const findTarget = (title: string) => {
    const matches = tHeaders.flatMap((x, i) => x && headerKey(x) === headerKey(title) ? [i] : []);
    if (matches.length > 1) throw new OpError('keyAmbiguousTarget', { title, columns: matches.map(colToLetters).join(', ') });
    return matches[0] ?? -1;
  };
  const out: { s: number; t: number }[] = [];
  if (!o.columns || o.columns.length === 0) {
    src.headers.forEach((h, i) => {
      if (sourceKeys.includes(i)) return;
      if (!h) {
        // Столбец без заголовка (в выгрузках так часто идёт название товара): пара — столбец с тем же номером, если и он без заголовка.
        if (!targetKeys.includes(i) && i < tHeaders.length && !tHeaders[i] && src.rows.some((r) => r[i] !== null)) out.push({ s: i, t: i });
        return;
      }
      const ti = findTarget(h);
      if (ti >= 0 && !targetKeys.includes(ti)) out.push({ s: i, t: ti });
    });
    if (out.length === 0 && !o.onlyMissing && !o.addMissing) throw new OpError('noCommonColumns', { from: src.label, to: twb.sheetName(tsheet) });
  } else for (const spec of o.columns) {
    if (typeof spec === 'string') {
      const s = resolveColumnIn(src.headers, spec);
      const title = src.headers[s];
      let tc = s;
      if (title && tHeaders.length > 0) {
        tc = findTarget(title);
        if (tc < 0) throw new OpError('columnNotFound', { name: title });
      }
      out.push({ s, t: tc });
    } else {
      out.push({ s: resolveColumnIn(src.headers, spec.from), t: twb.resolveColumn(tsheet, spec.to) });
    }
  }
  const targets = new Set<number>();
  for (const p of out) {
    if (p.s >= src.cols) throw new OpError('columnNotFound', { name: String(p.s + 1) });
    const column = twb.colLabel(tsheet, p.t);
    if (sourceKeys.includes(p.s) || targetKeys.includes(p.t)) throw new OpError('keyUsedForValues', { column });
    if (targets.has(p.t)) throw new OpError('keyRepeatedTarget', { column });
    targets.add(p.t);
  }
  return out;
}

/** Значения столбца для подбора ключа: сколько непустых и множество различных (с нормализацией). */
function distinctOf(values: Iterable<unknown>): { filled: number; set: Set<string> } {
  const set = new Set<string>();
  let filled = 0;
  for (const v of values) {
    const k = normKey(v);
    if (!k) continue;
    filled++;
    set.add(k);
  }
  return { filled, set };
}

/**
 * Ключ не указан: берём пару столбцов (источник → получатель), в которых больше всего одинаковых значений
 * и сами значения почти не повторяются (артикулы, коды, названия — а не «статус» или «категория»).
 * При равенстве выигрывают столбцы с одинаковыми заголовками, потом более левые.
 */
export function detectKeys(twb: Workbook, tsheet: number, src: SourceTable): { tKey: number; sKey: number } {
  const first = twb.hasHeader(tsheet) ? 1 : 0;
  const { rows: tRows, cols: tCols } = twb.size(tsheet);
  const tHeaders = twb.hasHeader(tsheet) ? twb.headers(tsheet) : [];
  const UNIQUE = 0.8;
  const tCand: { c: number; set: Set<string> }[] = [];
  for (let c = 0; c < tCols; c++) {
    const d = distinctOf(Array.from({ length: Math.max(tRows - first, 0) }, (_, i) => twb.value(tsheet, first + i, c)));
    if (d.filled > 0 && d.set.size / d.filled >= UNIQUE) tCand.push({ c, set: d.set });
  }
  let best: { tKey: number; sKey: number; hits: number; sameName: boolean } | null = null;
  for (let s = 0; s < src.cols; s++) {
    const d = distinctOf(src.rows.map((r) => r[s]));
    if (d.filled === 0 || d.set.size / d.filled < UNIQUE) continue;
    for (const cand of tCand) {
      let hits = 0;
      for (const k of d.set) if (cand.set.has(k)) hits++;
      if (hits === 0) continue;
      const sameName = !!src.headers[s] && headerKey(src.headers[s]) === headerKey(tHeaders[cand.c] ?? '');
      if (!best || hits > best.hits || (hits === best.hits && sameName && !best.sameName)) best = { tKey: cand.c, sKey: s, hits, sameName };
    }
  }
  if (!best) throw new OpError('keyNotDetected', { from: src.label, to: twb.sheetName(tsheet) });
  return best;
}

function missingRowsKey(wb: Workbook, sheet: number, src: SourceTable) {
  // В двух полностью разных выгрузках совпадений значений может не быть вообще.
  // Опираемся на заголовок лишь при одной однозначной паре столбцов-идентификаторов.
  const identifier = /^(артикул|артикул товар[ау]|код товар[ау]|штрихкод|штрих-код|sku|ean|gtin|product id)$/i; // i18n-ok: допустимые заголовки Excel
  if (!wb.hasHeader(sheet)) return null;
  const names = wb.headers(sheet).map(normKey);
  const candidates = src.headers.flatMap((h, sKey) => {
    const title = normKey(h);
    if (!identifier.test(title) || src.headers.filter((x) => normKey(x) === title).length !== 1) return [];
    const tKey = names.indexOf(title);
    return tKey >= 0 && tKey === names.lastIndexOf(title) ? [{ sKey, tKey }] : [];
  });
  return candidates.length === 1 ? candidates[0] : null;
}

export function planKeyTransfer(twb: Workbook, tsheet: number, src: SourceTable, o: KeyOptions): KeyPlan {
  const first = twb.hasHeader(tsheet) ? 1 : 0;
  const { rows: tRows, cols: tCols } = twb.size(tsheet);
  let targetKeys: number[];
  let sourceKeys: number[];
  if (!o.key && !o.fromKey) {
    const byHeader = o.onlyMissing ? missingRowsKey(twb, tsheet, src) : null;
    const { tKey, sKey } = byHeader ?? detectKeys(twb, tsheet, src);
    targetKeys = [tKey];
    sourceKeys = [sKey];
  } else {
    const refs = (value: KeyColumns) => typeof value === 'string' ? [value] : value;
    const targetRefs = refs((o.key ?? o.fromKey)!);
    const sourceRefs = refs((o.fromKey ?? o.key)!);
    if (targetRefs.length !== sourceRefs.length || targetRefs.length === 0) throw new OpError('keyPartCount');
    targetKeys = targetRefs.map((name) => {
      const col = twb.resolveColumn(tsheet, name);
      if (col >= tCols) throw new OpError('columnNotFound', { name });
      return col;
    });
    sourceKeys = sourceRefs.map((name) => {
      const col = resolveColumnIn(src.headers, name);
      if (col >= src.cols) throw new OpError('columnNotFound', { name });
      return col;
    });
    if (new Set(targetKeys).size !== targetKeys.length || new Set(sourceKeys).size !== sourceKeys.length) {
      throw new OpError('keyRepeatedPart');
    }
  }
  const pairs = columnPairs(twb, tsheet, src, o, sourceKeys, targetKeys);
  const conditionColumns = o.sourceFilter?.conditions.map((condition) => {
    const column = resolveColumnIn(src.headers, condition.column);
    if (column >= src.cols) throw new OpError('columnNotFound', { name: condition.column });
    return { ...condition, index: column };
  }) ?? [];
  const plan: KeyPlan = {
    writes: [], rowsTouched: 0, matched: 0, busy: 0, replaced: 0, missing: [], added: 0,
    targetKeys, sourceKeys, pairs, blankKeys: 0, duplicatesFrom: 0, duplicatesTo: 0,
    skippedDuplicates: 0, mergedTargets: 0, filteredRows: 0, existingRows: 0, protectedFormulas: 0, missingFormulas: false,
  };

  const index = new Map<string, number[]>();
  for (let r = first; r < tRows; r++) {
    const k = rowKey(targetKeys.map((col) => scalar(twb.value(tsheet, r, col))));
    if (!k) continue;
    const list = index.get(k);
    if (list) {
      list.push(r);
      plan.duplicatesTo++;
    } else index.set(k, [r]);
  }

  const sourceCounts = new Map<string, number>();
  if (o.skipDuplicates) for (const row of src.rows) {
    const key = rowKey(sourceKeys.map((col) => row[col]));
    if (key) sourceCounts.set(key, (sourceCounts.get(key) ?? 0) + 1);
  }
  const seen = new Map<string, number>(); // какой по счёту раз встретился ключ в источнике
  const touched = new Set<number>();
  const missingSeen = new Set<string>();
  const merges = twb.meta.get(tsheet)!.merges;
  let nextNew: number | undefined;

  src.rows.forEach((srow, i) => {
    const keyValues = sourceKeys.map((col) => srow[col]);
    const k = rowKey(keyValues);
    const occ = k ? seen.get(k) ?? 0 : 0;
    // Условия отбирают строки для записи. Номера повторов определяются всей исходной таблицей.
    if (k) seen.set(k, occ + 1);
    if (occ > 0) plan.duplicatesFrom++;
    const matches = (c: (typeof conditionColumns)[number]) => matchCondition(srow[c.index], c.op, c.value);
    if (conditionColumns.length && !(o.sourceFilter?.join === 'or' ? conditionColumns.some(matches) : conditionColumns.every(matches))) {
      plan.filteredRows++;
      return;
    }
    if (!k) {
      plan.blankKeys++;
      return;
    }
    // Одинаковые ключи сопоставляются по порядку появления: первая с первой, вторая со второй.
    const candidates = index.get(k);
    if (o.onlyMissing && candidates?.length) {
      plan.existingRows++;
      return;
    }
    if (o.skipDuplicates && ((sourceCounts.get(k) ?? 0) > 1 || (candidates?.length ?? 0) > 1)) {
      plan.skippedDuplicates++;
      return;
    }
    const target = candidates?.[occ];
    const rowId = src.rowIds[i];
    if (target === undefined) {
      if (!o.addMissing && !o.onlyMissing) {
        if (!missingSeen.has(k)) {
          missingSeen.add(k);
          plan.missing.push(keyValues.map((v) => String(v).trim()).join(' / '));
        }
        return;
      }
      if (nextNew === undefined) {
        const minRow = merges.reduce((row, merge) => Math.max(row, merge.r2 + 1), first);
        nextNew = Math.max(minRow, tRows);
        // После отмены HyperFormula может сохранить размер уже пустых строк.
        trailing: while (nextNew > minRow) {
          for (let col = 0; col < tCols; col++) {
            if (!isEmptyContent(twb.raw(tsheet, nextNew - 1, col))) break trailing;
          }
          nextNew--;
        }
      }
      const row = nextNew++;
      if (row >= 1_048_576) throw new OpError('rangeOutOfSheet', { range: String(row + 1) });
      plan.added++;
      touched.add(row);
      sourceKeys.forEach((col, j) => plan.writes.push({
        row, col: targetKeys[j], value: keyValues[j] as Scalar, fmt: src.fmts[i][col], from: { row: rowId, col },
      }));
      for (const p of pairs) {
        const v = srow[p.s];
        if (v !== null) plan.writes.push({ row, col: p.t, value: v, fmt: src.fmts[i][p.s], from: { row: rowId, col: p.s } });
      }
      return;
    }
    plan.matched++;
    for (const p of pairs) {
      const v = srow[p.s];
      if (v === null) continue;
      if (merges.some((m) => target >= m.r1 && target <= m.r2 && p.t >= m.c1 && p.t <= m.c2 && (target !== m.r1 || p.t !== m.c1))) {
        plan.mergedTargets++;
        continue;
      }
      const cur = twb.raw(tsheet, target, p.t);
      const busy = !isEmptyContent(cur);
      if (busy && o.fill === 'empty') {
        plan.busy++;
        continue;
      }
      if (o.keepFormulas && typeof cur === 'string' && cur.startsWith('=')) {
        plan.protectedFormulas++;
        continue;
      }
      const replacement = typeof v === 'string' ? protectText(v) : v;
      if (busy && cur === replacement) continue;
      if (busy) plan.replaced++;
      touched.add(target);
      plan.writes.push({ row: target, col: p.t, value: v, fmt: src.fmts[i][p.s], from: { row: rowId, col: p.s } });
    }
  });
  plan.rowsTouched = touched.size;
  plan.missingFormulas = plan.added > 0 && hasFormulas(twb, tsheet, plan);
  return plan;
}

/** Ключи новых строк копируются как идентификаторы; при переносе очищаются только поля данных. */
export function movedKeyCells(plan: KeyPlan): { row: number; col: number }[] {
  return plan.writes.filter((w) => !plan.sourceKeys.includes(w.from.col)).map((w) => w.from);
}

function rowKey(values: (Scalar | null)[]): string {
  if (values.length === 1) return normKey(values[0]);
  const parts = values.map(normKey);
  // Массив в JSON сохраняет границы компонентов даже при кавычках и разделителях в значениях.
  return parts.every(Boolean) ? JSON.stringify(parts) : '';
}

/** Записывает рассчитанный план в получатель (внутри транзакции). */
export function applyKeyPlan(wb: Workbook, sheet: number, plan: KeyPlan): void {
  if (plan.writes.length === 0) return;
  wb.mutate(() => {
    for (const w of plan.writes) {
      const value = typeof w.value === 'string' ? protectText(w.value) : w.value;
      wb.hf.setCellContents({ sheet, row: w.row, col: w.col }, value);
    }
  });
  // Даты и деньги не должны превратиться в голые числа: формат берётся из источника, если у ячейки своего нет.
  const withFmt = plan.writes.filter((w) => w.fmt);
  if (withFmt.length === 0) return;
  const m = wb.metaW(sheet);
  for (const w of withFmt) {
    const key = cellKey(w.row, w.col);
    const cur = m.cells.get(key) ?? {};
    if (cur.style?.numFmt) continue;
    m.cells.set(key, { ...cur, style: { ...(cur.style ?? {}), numFmt: w.fmt } });
  }
}

/** Отчёт о переносе: что перенесено и что пропущено. Описание — одна строка, подробности — пометки. */
function keyReport(wb: Workbook, tsheet: number, plan: KeyPlan, from: string, moved: number) {
  const to = wb.sheetName(tsheet);
  const key = plan.targetKeys.map((col) => wb.colLabel(tsheet, col)).join(' + ');
  const notes: string[] = [];
  if (plan.busy > 0) notes.push(t('note.busy', { n: plan.busy }));
  if (plan.skippedDuplicates > 0) notes.push(t('note.keySkippedDuplicates', { n: plan.skippedDuplicates }));
  if (plan.mergedTargets > 0) notes.push(t('note.keyMergedTargets', { n: plan.mergedTargets }));
  if (plan.filteredRows > 0) notes.push(t('note.keyFilteredRows', { n: plan.filteredRows }));
  if (plan.existingRows > 0) notes.push(t('note.keyExistingRows', { n: plan.existingRows }));
  if (plan.protectedFormulas > 0) notes.push(t('note.keyProtectedFormulas', { n: plan.protectedFormulas }));
  if (plan.added > 0) notes.push(t('note.added', { n: plan.added }));
  if (plan.missing.length > 0) {
    const list = plan.missing.slice(0, 5).join(', ') + (plan.missing.length > 5 ? ', …' : '');
    notes.push(t('note.missing', { to, n: plan.missing.length, list }));
  }
  if (moved > 0) notes.push(t('note.moved', { from, n: moved }));
  if (plan.missingFormulas) notes.push(t('note.addedFormulas'));
  const description =
    plan.writes.length === 0
      ? t('op.transferByKey.none', { from, key, rows: plan.matched })
      : t('op.transferByKey.done', { from, to, key, count: plan.writes.length, rows: plan.rowsTouched });
  return { description, overwritten: plan.replaced, notes };
}

/** Есть ли в таблице-получателе столбцы с формулами, которые в добавленных строках не заполнены. */
function hasFormulas(wb: Workbook, sheet: number, plan: KeyPlan): boolean {
  const { rows, cols } = wb.size(sheet);
  const written = new Set(plan.pairs.map((p) => p.t).concat(plan.targetKeys));
  const r = rows - 1;
  for (let c = 0; c < cols; c++) {
    if (written.has(c)) continue;
    const raw = wb.raw(sheet, r, c);
    if (typeof raw === 'string' && raw.startsWith('=')) return true;
  }
  return false;
}

// ───────────────────────── схемы ─────────────────────────

const keyFields = {
  key: zKeyColumns.optional().describe(t('schema.keyColAuto')),
  fromKey: zKeyColumns.optional().describe(t('schema.transferFromKey')),
  columns: z.array(zColumnSpec).optional().describe(t('schema.keyColumns')),
  fill: z.enum(['empty', 'all']).default('empty').describe(t('schema.keyFill')),
  addMissing: z.boolean().default(false).describe(t('schema.addMissing')),
  skipDuplicates: z.boolean().default(false).describe(t('schema.skipKeyDuplicates')),
  ...keySelectiveFields,
};

export const transferByKey = defineOp({
  name: 'transferByKey',
  title: t('op.transferByKey.title'),
  description: t('op.transferByKey.desc'),
  schema: z.object({
    sheet: zSheet,
    from: z.string().min(1).describe(t('schema.fromSheet')),
    ...keyFields,
    move: z.boolean().default(false).describe(t('schema.keyMove')),
  }),
  check(wb, p) {
    const to = wb.sheetId(p.sheet);
    const from = wb.sheetId(p.from);
    if (to === from) throw new OpError('keySameSheet');
    const src = readSourceTable(wb, from, q(wb.sheetName(from)));
    planKeyTransfer(wb, to, src, p); // ошибки столбцов — до выполнения
  },
  apply(wb, p) {
    const to = wb.sheetId(p.sheet);
    const from = wb.sheetId(p.from);
    const src = readSourceTable(wb, from, q(wb.sheetName(from)));
    const plan = planKeyTransfer(wb, to, src, p);
    applyKeyPlan(wb, to, plan);
    let moved = 0;
    if (p.move && plan.writes.length > 0) {
      moved = clearSourceCells(wb, from, movedKeyCells(plan));
    }
    return keyReport(wb, to, plan, src.label, moved);
  },
});

/** Очищает ячейки источника (значения; оформление остаётся). Возвращает, сколько очищено. */
export function clearSourceCells(wb: Workbook, sheet: number, cells: { row: number; col: number }[]): number {
  const unique = new Map(cells.map((c) => [cellKey(c.row, c.col), c]));
  if (unique.size === 0) return 0;
  wb.mutate(() => {
    for (const c of unique.values()) wb.hf.setCellContents({ sheet, row: c.row, col: c.col }, null);
  });
  return unique.size;
}

/**
 * Внутренняя операция сервиса: то же, что transferByKey, но источник — таблица из другого файла,
 * переданная как данные. В меню, командах и у ИИ её нет.
 */
export const importByKey = defineOp({
  name: 'importByKey',
  title: t('op.transferByKey.title'),
  description: t('op.transferByKey.desc'),
  schema: z.object({ sheet: zSheet, table: zSourceTable, ...keyFields }),
  check(wb, p) {
    planKeyTransfer(wb, wb.sheetId(p.sheet), p.table, p);
  },
  apply(wb, p) {
    const to = wb.sheetId(p.sheet);
    const plan = planKeyTransfer(wb, to, p.table, p);
    applyKeyPlan(wb, to, plan);
    return keyReport(wb, to, plan, p.table.label, 0);
  },
});

/** Внутренняя операция сервиса: убрать из файла-источника то, что перенесено в другой файл. */
export const clearCells = defineOp({
  name: 'clearCells',
  title: t('op.clearCells.title'),
  description: t('op.clearCells.desc'),
  schema: z.object({
    sheet: z.string().optional(),
    cells: z.array(z.object({ row: z.number().int().min(0), col: z.number().int().min(0) })),
    to: z.string(),
  }),
  check(wb, p) {
    wb.sheetId(p.sheet);
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const n = clearSourceCells(wb, sheet, p.cells);
    return { description: t('op.clearCells.done', { count: n, to: p.to }), overwritten: 0, notes: [] };
  },
});

// ───────────────────────── строки по списку ключей ─────────────────────────

/** Ключи другого листа: множество для «есть/нет» и порядок первого появления. */
function keysOf(wb: Workbook, sheet: number, ref: string): { set: Set<string>; order: Map<string, number> } {
  const col = wb.resolveColumn(sheet, ref);
  const first = wb.hasHeader(sheet) ? 1 : 0;
  const { rows } = wb.size(sheet);
  const order = new Map<string, number>();
  for (let r = first; r < rows; r++) {
    const k = normKey(wb.value(sheet, r, col));
    if (k && !order.has(k)) order.set(k, order.size);
  }
  return { set: new Set(order.keys()), order };
}

export const moveRowsByKey = defineOp({
  name: 'moveRowsByKey',
  title: t('op.moveRowsByKey.title'),
  description: t('op.moveRowsByKey.desc'),
  schema: z.object({
    sheet: zSheet,
    key: zColumn.describe(t('schema.keyCol')),
    other: z.string().min(1).describe(t('schema.otherSheet')),
    otherKey: z.string().min(1).optional().describe(t('schema.fromKey')),
    when: z.enum(['present', 'absent']).default('absent').describe(t('schema.when')),
    to: z
      .union([z.object({ sheet: z.string().min(1).describe(t('schema.destSheet')) }), z.enum(['start', 'end'])])
      .describe(t('schema.condTarget')),
    copy: z.boolean().default(false).describe(t('schema.condCopy')),
  }),
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const other = wb.sheetId(p.other);
    wb.resolveColumn(sheet, p.key);
    wb.resolveColumn(other, p.otherKey ?? p.key);
    if (sheet === other) throw new OpError('keySameSheet');
    if (p.copy && typeof p.to === 'string') throw new OpError('copyNeedsSheet');
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const other = wb.sheetId(p.other);
    const col = wb.resolveColumn(sheet, p.key);
    const { set } = keysOf(wb, other, p.otherKey ?? p.key);
    const first = wb.hasHeader(sheet) ? 1 : 0;
    const { rows } = wb.size(sheet);
    const matched: number[] = [];
    for (let r = first; r < rows; r++) {
      const k = normKey(wb.value(sheet, r, col));
      if (!k) continue; // строки без ключа не трогаем
      if (set.has(k) === (p.when === 'present')) matched.push(r);
    }
    const cond = t(p.when === 'present' ? 'cond.inSheet' : 'cond.notInSheet', { col: wb.colLabel(sheet, col), sheet: wb.sheetName(other) });
    return moveMatchedRows(wb, sheet, matched, p.to, p.copy, cond);
  },
});

export const orderRowsLike = defineOp({
  name: 'orderRowsLike',
  title: t('op.orderRowsLike.title'),
  description: t('op.orderRowsLike.desc'),
  schema: z.object({
    sheet: zSheet,
    key: zColumn.describe(t('schema.keyCol')),
    like: z.string().min(1).describe(t('schema.likeSheet')),
    likeKey: z.string().min(1).optional().describe(t('schema.fromKey')),
    rest: z.enum(['start', 'end']).default('end').describe(t('schema.restWhere')),
  }),
  check(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const like = wb.sheetId(p.like);
    wb.resolveColumn(sheet, p.key);
    wb.resolveColumn(like, p.likeKey ?? p.key);
    if (sheet === like) throw new OpError('keySameSheet');
    checkNoRowMerges(wb, sheet);
  },
  apply(wb, p) {
    const sheet = wb.sheetId(p.sheet);
    const like = wb.sheetId(p.like);
    const col = wb.resolveColumn(sheet, p.key);
    const { order } = keysOf(wb, like, p.likeKey ?? p.key);
    const first = wb.hasHeader(sheet) ? 1 : 0;
    const { rows } = wb.size(sheet);
    const data = Array.from({ length: Math.max(rows - first, 0) }, (_, i) => i);
    const rank = (i: number) => order.get(normKey(wb.value(sheet, first + i, col)));
    const inList = data.filter((i) => rank(i) !== undefined).sort((a, b) => rank(a)! - rank(b)! || a - b);
    const rest = data.filter((i) => rank(i) === undefined);
    const sorted = p.rest === 'start' ? [...rest, ...inList] : [...inList, ...rest];
    const newPos = Array.from({ length: rows }, (_, i) => i);
    sorted.forEach((oldIdx, pos) => (newPos[first + oldIdx] = first + pos));
    wb.mutate(() => wb.hf.setRowOrder(sheet, newPos));
    remapAxis(wb.metaW(sheet), 'row', (i) => (i < newPos.length ? newPos[i] : i));
    return {
      description: t('op.orderRowsLike.done', {
        like: wb.sheetName(like),
        key: wb.colLabel(sheet, col),
        count: inList.length,
        rest: rest.length,
        where: t(p.rest === 'start' ? 'where.start' : 'where.end'),
      }),
      overwritten: 0,
      notes: [],
    };
  },
});

// ───────────────────────── дописать строки ─────────────────────────

export const appendRows = defineOp({
  name: 'appendRows',
  title: t('op.appendRows.title'),
  description: t('op.appendRows.desc'),
  schema: z.object({
    sheet: zSheet,
    from: z.string().min(1).describe(t('schema.fromSheet')),
    uniqueBy: z.string().min(1).optional().describe(t('schema.uniqueBy')),
    move: z.boolean().default(false).describe(t('schema.appendMove')),
  }),
  check(wb, p) {
    const to = wb.sheetId(p.sheet);
    const from = wb.sheetId(p.from);
    if (to === from) throw new OpError('keySameSheet');
    if (p.uniqueBy) {
      wb.resolveColumn(to, p.uniqueBy);
      wb.resolveColumn(from, p.uniqueBy);
    }
  },
  apply(wb, p) {
    const to = wb.sheetId(p.sheet);
    const from = wb.sheetId(p.from);
    const src = readSourceTable(wb, from, q(wb.sheetName(from)));
    const tHeaders = wb.hasHeader(to) ? wb.headers(to) : [];
    // Столбцы сопоставляются по названию; если заголовков нет — по порядку.
    const map: { s: number; t: number }[] = [];
    if (tHeaders.length > 0 && src.headers.length > 0) {
      src.headers.forEach((h, i) => {
        const ti = h ? tHeaders.findIndex((x) => x && normKey(x) === normKey(h)) : -1;
        if (ti >= 0) map.push({ s: i, t: ti });
      });
      if (map.length === 0) throw new OpError('noCommonColumns', { from: src.label, to: wb.sheetName(to) });
    } else {
      for (let c = 0; c < src.cols; c++) map.push({ s: c, t: c });
    }
    const existing = new Set<string>();
    let uCol = -1;
    let sCol = -1;
    if (p.uniqueBy) {
      uCol = wb.resolveColumn(to, p.uniqueBy);
      sCol = resolveColumnIn(src.headers, p.uniqueBy);
      const first = wb.hasHeader(to) ? 1 : 0;
      for (let r = first; r < wb.size(to).rows; r++) {
        const k = normKey(wb.value(to, r, uCol));
        if (k) existing.add(k);
      }
    }
    let next = wb.size(to).rows;
    let skipped = 0;
    const done: { row: number; col: number }[] = [];
    let count = 0;
    wb.mutate(() => {
      src.rows.forEach((srow, i) => {
        if (srow.every((v) => v === null)) return;
        if (uCol >= 0) {
          const k = normKey(srow[sCol]);
          if (k && existing.has(k)) {
            skipped++;
            return;
          }
          if (k) existing.add(k);
        }
        for (const m of map) {
          const v = srow[m.s];
          if (v === null) continue;
          wb.hf.setCellContents({ sheet: to, row: next, col: m.t }, typeof v === 'string' ? protectText(v) : v);
          done.push({ row: src.rowIds[i], col: m.s });
        }
        next++;
        count++;
      });
    });
    let moved = 0;
    if (p.move && done.length > 0) moved = clearSourceCells(wb, from, done);
    const notes: string[] = [];
    if (skipped > 0) notes.push(t('note.skippedExisting', { n: skipped }));
    if (moved > 0) notes.push(t('note.moved', { from: src.label, n: moved }));
    const description = count === 0 ? t('op.appendRows.none', { from: src.label }) : t('op.appendRows.done', { from: src.label, to: wb.sheetName(to), count });
    return { description, overwritten: 0, notes };
  },
});
