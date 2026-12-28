// Каталог операций — единственная точка входа для всех способов управления.
// Новая операция добавляется в список ниже и сразу доступна меню, командам, рецептам и ИИ.
import { selectiveMove } from './selective';
import { redistributeStock, debitStock } from './stock';
import { z } from 'zod';
import { OpError } from '../errors';
import { moveColumns, moveRows, reorderColumns, reverseRows, sortRows } from './axis';
import { moveRowsByCondition } from './condition';
import { groupRows, moveValuesBetweenColumns, packColumn, splitByColumn } from './fill';
import { moveBlankRows, moveDuplicates, moveRowsToSheet, splitByCount, fillDown } from './tidy';
import { appendRows, clearCells, importByKey, moveRowsByKey, orderRowsLike, transferByKey } from './keys';
import { moveBlankColumns, moveColumnsToSheet, moveEveryNth, moveRowsByText, moveTopRows } from './pick';
import { collectSheets, columnsToRows, combineRows, copySheet, joinColumns, rowsToColumns, splitColumn, wrapList } from './reshape';
import { dealRows, mixRows, moveColumnsByText, moveRandomRows, moveRowsBetween, moveRowsNear, orderColumnsLike, shiftValues, sortColumnsByTotal, spaceRows, stackColumns, swapValues } from './arrange';
import { columnsToSheets, insertTotals, orderSheets, sheetsSideBySide, splitToRows } from './sheets';
import { copyRange, moveRange, moveSheet, swapRanges, transpose } from './ranges';
import type { Operation } from './types';
import { cutBlock, pasteClip } from '../transfer';

export const OPERATIONS: Operation[] = [
  moveColumns,
  moveRows,
  moveRange,
  swapRanges,
  reorderColumns,
  sortRows,
  reverseRows,
  moveRowsByCondition,
  transpose,
  moveSheet,
  copyRange,
  transferByKey,
  moveValuesBetweenColumns,
  moveRowsByKey,
  orderRowsLike,
  appendRows,
  groupRows,
  splitByColumn,
  packColumn,
  moveDuplicates,
  moveBlankRows,
  moveRowsToSheet,
  splitByCount,
  fillDown,
  redistributeStock,
  selectiveMove,
  moveEveryNth,
  moveTopRows,
  moveRowsByText,
  moveColumnsToSheet,
  moveBlankColumns,
  copySheet,
  collectSheets,
  splitColumn,
  joinColumns,
  wrapList,
  columnsToRows,
  rowsToColumns,
  combineRows,
  mixRows,
  moveRandomRows,
  moveRowsNear,
  moveRowsBetween,
  dealRows,
  spaceRows,
  orderColumnsLike,
  sortColumnsByTotal,
  moveColumnsByText,
  stackColumns,
  swapValues,
  shiftValues,
  splitToRows,
  insertTotals,
  columnsToSheets,
  sheetsSideBySide,
  orderSheets,
] as Operation[];

/**
 * Внутренние операции: их вызывает только сервис (перенос между файлами). В меню, встроенных
 * командах и у ИИ их нет — снаружи перенос между файлами виден как действие «Два файла рядом».
 */
export const INTERNAL_OPERATIONS: Operation[] = [pasteClip, cutBlock, importByKey, clearCells, debitStock] as Operation[];

const byName = new Map([...OPERATIONS, ...INTERNAL_OPERATIONS].map((o) => [o.name, o]));

export function getOp(name: string): Operation {
  const op = byName.get(name);
  if (!op) throw new OpError('unknownOperation', { name });
  return op;
}

/** Для команд, рецептов и вызовов из окна доступны только публичные операции. */
export function publicOp(name: string): Operation {
  const op = getOp(name);
  if (!OPERATIONS.includes(op)) throw new OpError('unknownOperation', { name });
  return op;
}

/** Проверка параметров по схеме; текст ошибки по-русски. */
export function parseParams(op: Operation, params: unknown): unknown {
  const r = op.schema.safeParse(params);
  if (r.success) return r.data;
  const details = r.error.issues.map((i) => `${i.path.join('.') || '—'}: ${i.message}`).join('; ');
  throw new OpError('badParams', { name: op.name, details });
}

/** Описание операций для ИИ (tools в формате OpenAI/OpenRouter). */
export function toolDefinitions() {
  return OPERATIONS.map((o) => ({
    type: 'function' as const,
    function: {
      name: o.name,
      description: `${o.title}. ${o.description}`,
      parameters: z.toJSONSchema(o.schema, { io: 'input' }),
    },
  }));
}
