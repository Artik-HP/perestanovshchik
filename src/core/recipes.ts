// Рецепты: записанные действия, которые повторяются без ИИ — бесплатно и всегда одинаково.
//
// Столбцы в рецепте привязаны к НАЗВАНИЯМ заголовков, а не к буквам: «#C» (так ссылается
// интерфейс) при записи заменяется на «Цена». Поэтому рецепт, записанный на файле А, работает
// на файле Б, где тот же столбец стоит в другом месте. Перевод делается перед выполнением
// каждого шага — пока буквы ещё указывают на те столбцы, которые имел в виду пользователь.
import { z } from 'zod';
import { colToLetters } from './address';
import type { OpCall } from './history';
import { publicOp } from './ops/registry';
import type { KeyColumns, SelectiveKeyOptions } from './key-schema';
import type { Workbook } from './workbook';

export interface RecipeStep {
  op: string;
  params: unknown;
  /** Что делает шаг, по-русски (из отчёта при записи). */
  description: string;
}

export interface Recipe {
  name: string;
  created: string;
  steps: RecipeStep[];
}

export const zRecipe = z.object({
  name: z.string().min(1),
  created: z.string().default(() => new Date().toISOString()),
  steps: z.array(z.object({ op: z.string(), params: z.unknown(), description: z.string().default('') })).min(1),
});

/** Операции «над текущим листом»: в рецепте лист не запоминается, рецепт работает на любом листе. */
const ON_CURRENT_SHEET = new Set([
  'moveColumns',
  'moveRows',
  'reorderColumns',
  'sortRows',
  'reverseRows',
  'moveRowsByCondition',
  'transferByKey',
  'moveValuesBetweenColumns',
  'moveRowsByKey',
  'orderRowsLike',
  'appendRows',
  'groupRows',
  'splitByColumn',
  'packColumn',
  'moveDuplicates',
  'moveBlankRows',
  'moveRowsToSheet',
  'splitByCount',
  'fillDown',
  'redistributeStock',
  'selectiveMove',
  'moveEveryNth',
  'moveTopRows',
  'moveRowsByText',
  'moveColumnsToSheet',
  'moveBlankColumns',
  'copySheet',
  'splitColumn',
  'joinColumns',
  'wrapList',
  'columnsToRows',
  'rowsToColumns',
  'combineRows',
  'mixRows',
  'moveRandomRows',
  'moveRowsNear',
  'moveRowsBetween',
  'dealRows',
  'spaceRows',
  'orderColumnsLike',
  'sortColumnsByTotal',
  'moveColumnsByText',
  'stackColumns',
  'swapValues',
  'shiftValues',
  'splitToRows',
  'insertTotals',
  'columnsToSheets',
]);

const normName = (s: string) => s.toLowerCase().replace(/ё/g, 'е').replace(/\s+/g, ' ').trim(); // i18n-ok: ё → е

/** Ссылка на столбец → название заголовка, если оно однозначно; иначе строгая буква «#C». */
function nameOf(wb: Workbook, sheet: number, ref: string): string {
  let col: number;
  try {
    col = wb.resolveColumn(sheet, ref);
  } catch {
    return ref; // ошибку покажет сама операция
  }
  if (wb.hasHeader(sheet)) {
    const headers = wb.headers(sheet);
    const h = headers[col];
    const unique = h && headers.filter((x) => normName(x) === normName(h)).length === 1;
    if (unique && !/^#?[A-Za-z]{1,3}$/.test(h)) return h;
  }
  return `#${colToLetters(col)}`;
}

/**
 * Вызов в виде для рецепта: столбцы — названиями, лист «текущий» не запоминается.
 * params — уже проверенные схемой операции.
 */
export function recipeCall(wb: Workbook, call: OpCall): OpCall {
  // Остальные операции записываются как есть (параметры после проверки не меняются; копировать
  // их незачем — у переноса между файлами там весь переносимый блок).
  if (!ON_CURRENT_SHEET.has(call.op)) return call;
  const p = structuredClone(call.params) as Record<string, unknown>;
  let sheet: number;
  try {
    sheet = wb.sheetId(p.sheet as string | undefined);
  } catch {
    return { op: call.op, params: p };
  }
  const name = (r: string) => nameOf(wb, sheet, r);
  switch (call.op) {
    case 'moveColumnsByText':
    case 'moveColumns': {
      if (p.columns) p.columns = (p.columns as string[]).map(name);
      const tg = p.target as { before?: string; after?: string } | string;
      if (typeof tg === 'object') p.target = tg.before !== undefined ? { before: name(tg.before) } : { after: name(tg.after!) };
      break;
    }
    case 'reorderColumns':
      if (p.order) p.order = (p.order as string[]).map(name);
      break;
    case 'sortRows':
      p.keys = (p.keys as { column: string }[]).map((k) => ({ ...k, column: name(k.column) }));
      break;
    case 'moveRowsByCondition':
      p.conditions = (p.conditions as { column: string }[]).map((c) => ({ ...c, column: name(c.column) }));
      break;
    case 'moveValuesBetweenColumns':
      p.from = name(p.from as string);
      p.to = name(p.to as string);
      if (p.conditions) p.conditions = (p.conditions as { column: string }[]).map((c) => ({ ...c, column: name(c.column) }));
      break;
    case 'redistributeStock':
      if (p.storeColumn) {
        p.storeColumn = name(p.storeColumn as string);
        p.quantity = name(p.quantity as string);
        p.keys = (p.keys as string[]).map(name);
      } else {
        p.from = name(p.from as string);
        p.targets = (p.targets as string[]).map(name);
      }
      break;
    case 'packColumn':
    case 'fillDown':
    case 'moveRowsByText':
    case 'moveColumnsToSheet':
    case 'joinColumns':
    case 'columnsToRows':
    case 'sortColumnsByTotal':
    case 'shiftValues':
      if (p.columns) p.columns = (p.columns as string[]).map(name);
      break;
    case 'moveDuplicates':
      if (p.key) p.key = name(p.key as string);
      break;
    case 'groupRows':
    case 'splitByColumn':
    case 'moveTopRows':
    case 'splitColumn':
    case 'wrapList':
    case 'splitToRows':
      p.column = name(p.column as string);
      break;
    case 'rowsToColumns':
      p.rows = (p.rows as string[]).map(name);
      p.column = name(p.column as string);
      p.values = name(p.values as string);
      break;
    case 'combineRows':
      p.key = (p.key as string[]).map(name);
      p.sum = (p.sum as string[]).map(name);
      break;
    case 'mixRows':
      if (p.alternateBy) p.alternateBy = name(p.alternateBy as string);
      break;
    case 'spaceRows':
      if (p.column) p.column = name(p.column as string);
      break;
    case 'stackColumns':
      p.columns = (p.columns as string[]).map(name);
      p.under = name(p.under as string);
      break;
    case 'swapValues':
      p.a = name(p.a as string);
      p.b = name(p.b as string);
      if (p.conditions) p.conditions = (p.conditions as { column: string }[]).map((c) => ({ ...c, column: name(c.column) }));
      break;
    case 'insertTotals':
      p.column = name(p.column as string);
      p.sum = (p.sum as string[]).map(name);
      break;
    case 'columnsToSheets':
      p.columns = (p.columns as string[]).map(name);
      p.keep = (p.keep as string[]).map(name);
      break;
    case 'moveRowsByKey':
    case 'orderRowsLike':
      // Ключ — столбец ЭТОЙ таблицы; столбцы другой таблицы названы своими заголовками и остаются как есть.
      p.key = name(p.key as string);
      break;
    case 'transferByKey': {
      const sourceSheet = wb.sheetId(p.from as string);
      const sourceName = (ref: string) => nameOf(wb, sourceSheet, ref);
      const key = (p.key ?? p.fromKey) as KeyColumns | undefined;
      const fromKey = (p.fromKey ?? p.key) as KeyColumns | undefined;
      if (key && fromKey) {
        p.key = Array.isArray(key) ? key.map(name) : name(key);
        p.fromKey = Array.isArray(fromKey) ? fromKey.map(sourceName) : sourceName(fromKey);
      }
      const targetFilter = p.targetFilter as SelectiveKeyOptions['targetFilter'];
      if (targetFilter) p.targetFilter = { ...targetFilter, conditions: targetFilter.conditions.map((c) => ({ ...c, column: name(c.column) })) };
      const filter = p.sourceFilter as SelectiveKeyOptions['sourceFilter'];
      if (filter) p.sourceFilter = { ...filter, conditions: filter.conditions.map((c) => ({ ...c, column: sourceName(c.column) })) };
      if (p.columns) {
        p.columns = (p.columns as (string | { from: string; to: string })[]).map((col) =>
          typeof col === 'string' ? sourceName(col) : { from: sourceName(col.from), to: name(col.to) },
        );
      }
      break;
    }
  }
  delete p.sheet;
  return { op: call.op, params: p };
}

/** Шаги рецепта → вызовы для выполнения на листе sheetName. */
export function recipeCalls(recipe: Recipe, sheetName: string): OpCall[] {
  return recipe.steps.map((s) => {
    publicOp(s.op); // неизвестная операция — понятная ошибка до выполнения
    const params = { ...(s.params as Record<string, unknown>) };
    if (ON_CURRENT_SHEET.has(s.op) && params.sheet === undefined) params.sheet = sheetName;
    return { op: s.op, params };
  });
}
