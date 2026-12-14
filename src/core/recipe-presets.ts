// Готовые рецепты-образцы.
//
// Два уровня:
//  • «Основной набор» (presetRecipes) — около двадцати самых нужных рецептов. Они появляются при
//    первом запуске и по кнопке «Добавить основной набор» в окне «Рецепты».
//  • «Каталог» (catalogRecipes) — основной набор и несколько сотен рецептов, которые строятся из шаблонов:
//    столбцы × действия. Из каталога пользователь сам выбирает нужное в окне «Каталог образцов».
//
// Часть образцов работает на любой таблице (столбцы A, B, C…, обратный порядок строк, пустые ячейки,
// дубликаты). Остальные ссылаются на типичные заголовки — «Дата», «Сумма», «Статус», «Остаток»:
// если такого столбца в файле нет, рецепт ничего не меняет и называет недостающий заголовок.
//
// Все тексты — в ru.json: названия столбцов (preset.h.*), значения (preset.status.*, preset.rule.*),
// шаблоны названий и шагов (preset.<ключ>.name / .step).
import { t } from './i18n';
import type { Recipe, RecipeStep } from './recipes';

export const PRESET_CATEGORIES = ['columns', 'rows', 'sort', 'tidy', 'sheets', 'status', 'numbers', 'text', 'stores', 'values', 'pieces', 'combo'] as const;
export type PresetCategory = (typeof PRESET_CATEGORIES)[number];

export interface CatalogEntry {
  category: PresetCategory;
  /** Входит в основной набор: появляется при первом запуске. */
  core: boolean;
  recipe: Recipe;
}

type Vars = Record<string, string | number>;
interface Cond {
  column: string;
  op: string;
  value?: string | number;
}
/** [операция, параметры, ключ текста шага (по умолчанию — ключ рецепта), переменные шага (по умолчанию — рецепта)] */
type Spec = [op: string, params: unknown, key?: string, vars?: Vars];

const LETTERS = ['A', 'B', 'C', 'D', 'E', 'F'];

const TEXT_SORT = ['name', 'product', 'article', 'client', 'manager', 'store', 'warehouse', 'city', 'category', 'status', 'surname', 'fio', 'supplier', 'brand', 'country', 'nameUa', 'categoryUa'];
const NUM_SORT = ['price', 'sum', 'qty', 'stock', 'discount', 'cost', 'income', 'expense', 'order', 'begin', 'end', 'weight', 'rating', 'qtyUa', 'stockUa', 'priceUa', 'sumUa'];
const DATE_SORT = ['date', 'dateShip', 'dateOrder', 'dateCreate', 'dateDeliver', 'dateDue'];
const POS_COLS = ['name', 'product', 'article', 'client', 'manager', 'store', 'warehouse', 'category', 'status', 'date', 'price', 'sum', 'qty', 'stock', 'order', 'income', 'expense'];
const AFTER: [string, string][] = [
  ['name', 'article'],
  ['product', 'article'],
  ['qty', 'product'],
  ['price', 'qty'],
  ['sum', 'price'],
  ['stock', 'qty'],
  ['status', 'client'],
  ['date', 'client'],
];
const EMPTY_COLS = ['phone', 'mail', 'address', 'comment', 'price', 'sum', 'qty', 'stock', 'date', 'status', 'category', 'article', 'client', 'manager', 'city', 'name', 'product', 'order', 'income', 'expense'];
const DUP_COLS = ['article', 'name', 'product', 'client', 'phone', 'mail', 'fio', 'order'];
const GROUP_COLS = ['name', 'product', 'article', 'client', 'manager', 'store', 'warehouse', 'city', 'category', 'status', 'supplier', 'brand', 'country', 'categoryUa'];
const SPLIT_COLS = ['client', 'manager', 'store', 'warehouse', 'city', 'category', 'status', 'supplier', 'brand', 'country', 'categoryUa'];
const STATUSES = ['paid', 'shipped', 'delivered', 'canceled', 'new', 'inWork', 'returned', 'waiting', 'done', 'overdue', 'completed', 'accepted', 'draft', 'closed'];
const THR_COLS = ['sum', 'price', 'cost'];
const THRS = [100, 1000, 10000];
const ZERO_COLS = ['sum', 'price', 'qty', 'stock', 'income', 'expense', 'order', 'qtyUa', 'stockUa'];
const LOW_COLS = ['stock', 'stockUa'];
const LOWS = [5, 10, 20];
const RANGES: [number, number][] = [
  [100, 1000],
  [1000, 10000],
  [10000, 100000],
];
const CITIES = ['msk', 'spb', 'kyiv', 'minsk', 'odesa', 'kharkiv', 'dnipro', 'lviv', 'nsk', 'ekb', 'almaty'];
/** Правила по тексту: [номер правила в ru.json, столбец, вид сравнения]. */
const RULES: [string, string, 'contains' | 'startsWith' | 'notContains'][] = [
  ['sale', 'name', 'contains'],
  ['markdown', 'name', 'contains'],
  ['set', 'name', 'contains'],
  ['kit', 'name', 'contains'],
  ['gift', 'name', 'contains'],
  ['novelty', 'name', 'contains'],
  ['pSale', 'product', 'contains'],
  ['pMarkdown', 'product', 'contains'],
  ['pSet', 'product', 'contains'],
  ['mailBad', 'mail', 'notContains'],
  ['phone7', 'phone', 'startsWith'],
  ['phone380', 'phone', 'startsWith'],
  ['phone8', 'phone', 'startsWith'],
  ['addrMsk', 'address', 'contains'],
  ['addrKyiv', 'address', 'contains'],
  ['addrSpb', 'address', 'contains'],
  ['ooo', 'client', 'contains'],
  ['ip', 'client', 'contains'],
  ['ao', 'client', 'contains'],
  ['tov', 'client', 'contains'],
  ['fop', 'client', 'contains'],
];
/** Сортировки по двум столбцам: [первый, второй, второй — по убыванию]. */
const TWO: [string, string, boolean][] = [
  ['category', 'name', false],
  ['category', 'price', true],
  ['category', 'stock', false],
  ['store', 'date', false],
  ['store', 'sum', true],
  ['client', 'date', true],
  ['manager', 'sum', true],
  ['status', 'date', false],
  ['city', 'client', false],
  ['warehouse', 'article', false],
  ['categoryUa', 'article', false],
  ['brand', 'price', false],
  ['supplier', 'name', false],
  ['date', 'store', false],
];
/** Порядок по списку значений: [номер списка в ru.json, заголовок столбца]. */
const ORDERS: [string, string][] = [
  ['statusFlow', 'status'],
  ['statusBack', 'status'],
  ['priority', 'priority'],
  ['size', 'size'],
  ['month', 'month'],
  ['weekday', 'weekday'],
];

const cap = (s: string) => s.charAt(0).toUpperCase() + s.slice(1);
const asc = (column: string) => ({ column });
const desc = (column: string) => ({ column, descending: true });
const sheetTo = (sheet: string) => ({ sheet });
/** Перенос строк по условию: на лист, в конец; копия — только для листа. */
const byCond = (conditions: Cond[], to: string | { sheet: string }, opts: { copy?: boolean; join?: 'and' | 'or' } = {}): Spec => [
  'moveRowsByCondition',
  { conditions, join: opts.join ?? 'and', to, ...(opts.copy ? { copy: true } : {}) },
];
const sortBy = (...keys: object[]): Spec => ['sortRows', { keys }];
/** Тот же шаг, но с текстом из другого ключа ru.json. */
const withKey = (s: Spec, key: string): Spec => [s[0], s[1], key];

function build(created: string): CatalogEntry[] {
  const out: CatalogEntry[] = [];
  const H = (id: string) => t(`preset.h.${id}`);
  const add = (category: PresetCategory, key: string, vars: Vars, specs: Spec[], core = false) => {
    const steps: RecipeStep[] = specs.map(([op, params, k = key, v = vars]) => ({ op, params, description: t(`preset.${k}.step`, v) }));
    out.push({ category, core, recipe: { name: t(`preset.${key}.name`, vars), created, steps } });
  };

  // ───────── основной набор ─────────
  const col = { date: H('date'), sum: H('sum'), status: H('status'), stock: H('stock') };
  const sheet = {
    paid: t('preset.sheet.paid'),
    archive: t('preset.sheet.archive'),
    big: t('preset.sheet.big'),
    dup: t('preset.sheet.dup'),
    blank: t('preset.sheet.blank'),
  };
  const paid = t('preset.value.paid');
  const big = 10000;
  add('columns', 'alphabetical', {}, [['reorderColumns', { preset: 'alphabetical' }]], true);
  add('columns', 'reverseCols', {}, [['reorderColumns', { preset: 'reverse' }]], true);
  add('rows', 'reverseRows', {}, [['reverseRows', {}]], true);
  add('sort', 'firstCol', {}, [sortBy(asc('#A'))], true);
  add('columns', 'firstColToEnd', {}, [['moveColumns', { columns: ['#A'], target: 'end' }]], true);
  add('tidy', 'blanksDown', {}, [byCond([{ column: '#A', op: 'empty' }], 'end')], true);
  add('tidy', 'packAll', {}, [['packColumn', {}]], true);
  add('sheets', 'groupFirst', {}, [['groupRows', { column: '#A' }]], true);
  add('sheets', 'splitFirst', {}, [['splitByColumn', { column: '#A' }]], true);
  add('tidy', 'dupToSheet', { sheet: sheet.dup }, [['moveDuplicates', { keep: 'first', to: sheetTo(sheet.dup) }]], true);
  add('tidy', 'blankToSheet', { sheet: sheet.blank }, [['moveBlankRows', { to: sheetTo(sheet.blank) }]], true);
  add('tidy', 'fillDownAll', {}, [['fillDown', {}]], true);
  add('sort', 'newestFirst', { col: col.date }, [sortBy(desc(col.date))], true);
  add('sort', 'biggestFirst', { col: col.sum }, [sortBy(desc(col.sum))], true);
  add('sort', 'dateThenSum', { date: col.date, sum: col.sum }, [sortBy(asc(col.date), desc(col.sum))], true);
  add('columns', 'sumToEnd', { col: col.sum }, [['moveColumns', { columns: [col.sum], target: 'end' }]], true);
  add('status', 'paidToSheet', { col: col.status, value: paid, sheet: sheet.paid }, [byCond([{ column: col.status, op: 'eq', value: paid }], sheetTo(sheet.paid))], true);
  add('numbers', 'zeroStockToArchive', { col: col.stock, sheet: sheet.archive }, [byCond([{ column: col.stock, op: 'eq', value: 0 }], sheetTo(sheet.archive))], true);
  add('numbers', 'copyBig', { col: col.sum, value: big, sheet: sheet.big }, [byCond([{ column: col.sum, op: 'ge', value: big }], sheetTo(sheet.big), { copy: true })], true);
  add(
    'combo',
    'dateFirstNewest',
    {},
    [
      ['moveColumns', { columns: [col.date], target: 'start' }, 'dateToStart', { col: col.date }],
      ['sortRows', { keys: [desc(col.date)] }, 'newestFirst', { col: col.date }],
    ],
    true,
  );

  // ───────── сортировка ─────────
  for (const c of TEXT_SORT) {
    add('sort', 'sortTextAsc', { col: H(c) }, [sortBy(asc(H(c)))]);
    add('sort', 'sortTextDesc', { col: H(c) }, [sortBy(desc(H(c)))]);
  }
  for (const c of NUM_SORT) {
    add('sort', 'sortNumAsc', { col: H(c) }, [sortBy(asc(H(c)))]);
    add('sort', 'sortNumDesc', { col: H(c) }, [sortBy(desc(H(c)))]);
  }
  for (const c of DATE_SORT) {
    add('sort', 'sortDateAsc', { col: H(c) }, [sortBy(asc(H(c)))]);
    if (c !== 'date') add('sort', 'sortDateDesc', { col: H(c) }, [sortBy(desc(H(c)))]);
  }
  for (const [a, b, down] of TWO) {
    add('sort', down ? 'sortTwoDesc' : 'sortTwo', { a: H(a), b: H(b) }, [sortBy(asc(H(a)), down ? desc(H(b)) : asc(H(b)))]);
  }
  for (const [id, header] of ORDERS) {
    const list = t(`preset.order.${id}`);
    add('sort', 'sortCustom', { col: H(header), list }, [sortBy({ column: H(header), customOrder: list.split(', ') })]);
  }
  add('sort', 'sortLetterDesc', { col: 'A' }, [sortBy(desc('#A'))]);
  for (const l of LETTERS.slice(1)) {
    add('sort', 'sortLetterAsc', { col: l }, [sortBy(asc(`#${l}`))]);
    add('sort', 'sortLetterDesc', { col: l }, [sortBy(desc(`#${l}`))]);
  }

  // ───────── порядок столбцов ─────────
  for (const c of POS_COLS) {
    add('columns', 'colToStart', { col: H(c) }, [['moveColumns', { columns: [H(c)], target: 'start' }]]);
    if (c !== 'sum') add('columns', 'colToEnd', { col: H(c) }, [['moveColumns', { columns: [H(c)], target: 'end' }]]);
  }
  for (const [a, b] of AFTER) add('columns', 'colAfter', { a: H(a), b: H(b) }, [['moveColumns', { columns: [H(a)], target: { after: H(b) } }]]);
  for (const l of LETTERS.slice(1)) {
    add('columns', 'colLetterStart', { col: l }, [['moveColumns', { columns: [`#${l}`], target: 'start' }]]);
    add('columns', 'colLetterEnd', { col: l }, [['moveColumns', { columns: [`#${l}`], target: 'end' }]]);
  }
  for (let i = 0; i + 1 < LETTERS.length; i++) {
    add('columns', 'colSwap', { a: LETTERS[i], b: LETTERS[i + 1] }, [['moveColumns', { columns: [`#${LETTERS[i + 1]}`], target: { before: `#${LETTERS[i]}` } }]]);
  }

  // ───────── порядок строк ─────────
  for (const n of [5, 10, 20]) add('rows', 'rowsFirstToEnd', { n }, [['moveRows', { rows: [{ from: 2, to: n + 1 }], target: 'end' }]]);

  // ───────── пустые ячейки и дубликаты ─────────
  for (const c of EMPTY_COLS) {
    const v = { col: H(c), sheet: t('preset.tpl.emptySheet', { col: H(c) }) };
    add('tidy', 'emptyEnd', v, [byCond([{ column: H(c), op: 'empty' }], 'end')]);
    add('tidy', 'emptySheet', v, [byCond([{ column: H(c), op: 'empty' }], sheetTo(v.sheet))]);
    add('tidy', 'fillCol', v, [['fillDown', { columns: [H(c)] }]]);
    add('tidy', 'packCol', v, [['packColumn', { columns: [H(c)] }]]);
  }
  add('tidy', 'commentCopy', { col: H('comment'), sheet: t('preset.tpl.commentSheet') }, [byCond([{ column: H('comment'), op: 'notEmpty' }], sheetTo(t('preset.tpl.commentSheet')), { copy: true })]);
  for (const c of DUP_COLS) {
    const v = { col: H(c), sheet: t('preset.tpl.dupSheet', { col: H(c) }) };
    add('tidy', 'dupKeyFirst', v, [['moveDuplicates', { key: H(c), keep: 'first', to: sheetTo(v.sheet) }]]);
    add('tidy', 'dupKeyLast', v, [['moveDuplicates', { key: H(c), keep: 'last', to: sheetTo(v.sheet) }]]);
    add('tidy', 'dupKeyEnd', v, [['moveDuplicates', { key: H(c), keep: 'first', to: 'end' }]]);
  }
  add('tidy', 'dupEnd', {}, [['moveDuplicates', { keep: 'first', to: 'end' }]]);
  add('tidy', 'dupLast', { sheet: sheet.dup }, [['moveDuplicates', { keep: 'last', to: sheetTo(sheet.dup) }]]);
  add('tidy', 'dupCopy', { sheet: sheet.dup }, [['moveDuplicates', { keep: 'first', to: sheetTo(sheet.dup), copy: true }]]);
  add('tidy', 'blankEnd', {}, [['moveBlankRows', { to: 'end' }]]);
  add('tidy', 'blankCopy', { sheet: sheet.blank }, [['moveBlankRows', { to: sheetTo(sheet.blank), copy: true }]]);

  // ───────── разложить по листам ─────────
  for (const c of GROUP_COLS) add('sheets', 'groupCol', { col: H(c) }, [['groupRows', { column: H(c) }]]);
  for (const c of SPLIT_COLS) add('sheets', 'splitCol', { col: H(c) }, [['splitByColumn', { column: H(c) }]]);

  // ───────── статусы ─────────
  for (const id of STATUSES) {
    const value = t(`preset.status.${id}`);
    const v = { col: H('status'), value, sheet: cap(value) };
    add('status', 'statusToSheet', v, [byCond([{ column: H('status'), op: 'eq', value }], sheetTo(v.sheet))]);
    add('status', 'statusCopy', v, [byCond([{ column: H('status'), op: 'eq', value }], sheetTo(v.sheet), { copy: true })]);
    add('status', 'statusToEnd', v, [byCond([{ column: H('status'), op: 'eq', value }], 'end')]);
  }

  // ───────── суммы, количество, остатки ─────────
  for (const c of THR_COLS) {
    for (const n of THRS) {
      const hi = { col: H(c), n, sheet: t('preset.tpl.fromSheet', { col: H(c), n }) };
      const lo = { col: H(c), n, sheet: t('preset.tpl.toSheet', { col: H(c), n }) };
      add('numbers', 'geMove', hi, [byCond([{ column: H(c), op: 'ge', value: n }], sheetTo(hi.sheet))]);
      add('numbers', 'geCopy', hi, [byCond([{ column: H(c), op: 'ge', value: n }], sheetTo(hi.sheet), { copy: true })]);
      add('numbers', 'ltMove', lo, [byCond([{ column: H(c), op: 'lt', value: n }], sheetTo(lo.sheet))]);
    }
  }
  for (const [a, b] of RANGES) {
    const v = { col: H('sum'), a, b, sheet: t('preset.tpl.rangeSheet', { col: H('sum'), a, b }) };
    add('numbers', 'rangeMove', v, [
      byCond(
        [
          { column: H('sum'), op: 'ge', value: a },
          { column: H('sum'), op: 'lt', value: b },
        ],
        sheetTo(v.sheet),
      ),
    ]);
  }
  for (const c of ZERO_COLS) {
    const v = { col: H(c), sheet: t('preset.tpl.zeroSheet', { col: H(c) }), neg: t('preset.tpl.negSheet', { col: H(c) }) };
    add('numbers', 'zeroSheet', v, [byCond([{ column: H(c), op: 'eq', value: 0 }], sheetTo(v.sheet))]);
    add('numbers', 'zeroEnd', v, [byCond([{ column: H(c), op: 'eq', value: 0 }], 'end')]);
    add('numbers', 'negSheet', { ...v, sheet: v.neg }, [byCond([{ column: H(c), op: 'lt', value: 0 }], sheetTo(v.neg))]);
  }
  for (const c of LOW_COLS) {
    for (const n of LOWS) {
      const v = { col: H(c), n, sheet: t('preset.tpl.lowSheet', { col: H(c), n }) };
      add('numbers', 'lowCopy', v, [byCond([{ column: H(c), op: 'lt', value: n }], sheetTo(v.sheet), { copy: true })]);
      add('numbers', 'lowMove', v, [byCond([{ column: H(c), op: 'lt', value: n }], sheetTo(v.sheet))]);
    }
  }

  // ───────── текст и контакты ─────────
  const ruleKey = { contains: 'ruleContains', startsWith: 'ruleStarts', notContains: 'ruleNot' } as const;
  for (const [id, c, kind] of RULES) {
    const value = t(`preset.rule.${id}.value`);
    const v = { col: H(c), value, sheet: t(`preset.rule.${id}.sheet`) };
    add('text', ruleKey[kind], v, [byCond([{ column: H(c), op: kind, value }], sheetTo(v.sheet))]);
  }
  for (const id of CITIES) {
    const value = t(`preset.city.${id}`);
    add('text', 'cityToSheet', { col: H('city'), value }, [byCond([{ column: H('city'), op: 'eq', value }], sheetTo(value))]);
  }

  // ───────── магазины и склады ─────────
  for (let n = 1; n <= 9; n++) {
    const value = t('preset.tpl.storeValue', { n });
    for (let m=1; m<=9; m++) {
      if(m===n)continue;
      const to=t('preset.tpl.storeValue',{n:m});
      add('stores','balance',{from:value,to},[['redistributeStock',{from:value,targets:[to],stock:{mode:'balance'}}]]);
    }
    const v = { col: H('store'), value };
    add('stores', 'storeMove', v, [byCond([{ column: H('store'), op: 'eq', value }], sheetTo(value))]);
    add('stores', 'storeCopy', v, [byCond([{ column: H('store'), op: 'eq', value }], sheetTo(value), { copy: true })]);
  }
  for (let n = 1; n <= 5; n++) {
    const value = t('preset.tpl.warehouseValue', { n });
    add('stores', 'warehouseMove', { col: H('warehouse'), value }, [byCond([{ column: H('warehouse'), op: 'eq', value }], sheetTo(value))]);
  }

  // ───────── значения между столбцами ─────────
  const pairs: [string, string][] = [];
  for (let i = 0; i + 1 < LETTERS.length; i++) pairs.push([LETTERS[i], LETTERS[i + 1]], [LETTERS[i + 1], LETTERS[i]]);
  for (const [to, from] of pairs) {
    const v = { from, to };
    add('values', 'valuesMove', v, [['moveValuesBetweenColumns', { from: `#${from}`, to: `#${to}`, fill: 'empty', copy: false }]]);
    add('values', 'valuesCopy', v, [['moveValuesBetweenColumns', { from: `#${from}`, to: `#${to}`, fill: 'empty', copy: true }]]);
  }
  for (let i = 0; i + 1 < LETTERS.length; i++) {
    add('values', 'valuesAll', { from: LETTERS[i + 1], to: LETTERS[i] }, [['moveValuesBetweenColumns', { from: `#${LETTERS[i + 1]}`, to: `#${LETTERS[i]}`, fill: 'all', copy: true }]]);
  }

  // ───────── разбивка на части ─────────
  for (const n of [10, 20, 25, 50, 100, 200, 250, 500, 1000, 5000]) add('pieces', 'splitN', { n }, [['splitByCount', { count: n }]]);
  for (const n of [10, 50, 100]) {
    const v = { n, sheet: t('preset.tpl.firstSheet', { n }) };
    add('pieces', 'firstMove', v, [['moveRowsToSheet', { rows: [{ from: 2, to: n + 1 }], to: sheetTo(v.sheet) }]]);
    add('pieces', 'firstCopy', v, [['moveRowsToSheet', { rows: [{ from: 2, to: n + 1 }], to: sheetTo(v.sheet), copy: true }]]);
  }

  // ───────── наборы из нескольких шагов ─────────
  const date = H('date');
  const sum = H('sum');
  const stock = H('stock');
  const phone = H('phone');
  const mail = H('mail');
  const sh = (key: string) => t(`preset.combo.${key}.sheet`);
  add('combo', 'cleanAll', { s1: sheet.blank, s2: sheet.dup }, [
    ['moveBlankRows', { to: sheetTo(sheet.blank) }, 'cleanAll1'],
    ['moveDuplicates', { keep: 'first', to: sheetTo(sheet.dup) }, 'cleanAll2'],
    ['packColumn', {}, 'cleanAll3'],
  ]);
  add('combo', 'cleanSort', {}, [['moveBlankRows', { to: 'end' }, 'cleanSort1'], withKey(sortBy(asc('#A')), 'cleanSort2')]);
  add('combo', 'fillGroup', {}, [
    ['fillDown', {}, 'fillGroup1'],
    ['groupRows', { column: '#A' }, 'fillGroup2'],
  ]);
  add('combo', 'dupBlankSheets', { s1: sheet.dup, s2: sheet.blank }, [
    ['moveDuplicates', { keep: 'first', to: sheetTo(sheet.dup) }, 'dupBlankSheets1'],
    ['moveBlankRows', { to: sheetTo(sheet.blank) }, 'dupBlankSheets2'],
  ]);
  add('combo', 'importClean', { s1: sheet.dup }, [
    ['fillDown', {}, 'importClean1'],
    ['moveDuplicates', { keep: 'first', to: sheetTo(sheet.dup) }, 'importClean2'],
    ['moveBlankRows', { to: 'end' }, 'importClean3'],
  ]);
  add('combo', 'printReady', {}, [
    ['moveBlankRows', { to: 'end' }, 'printReady1'],
    ['reorderColumns', { preset: 'alphabetical' }, 'printReady2'],
  ]);
  add('combo', 'paidReport', { col: H('status'), value: paid, sheet: sh('paidReport'), date }, [
    withKey(byCond([{ column: H('status'), op: 'eq', value: paid }], sheetTo(sh('paidReport'))), 'paidReport1'),
    withKey(sortBy(desc(date)), 'paidReport2'),
  ]);
  add('combo', 'bigTop', { col: sum, value: big, sheet: sh('bigTop') }, [
    withKey(sortBy(desc(sum)), 'bigTop1'),
    withKey(byCond([{ column: sum, op: 'ge', value: big }], sheetTo(sh('bigTop')), { copy: true }), 'bigTop2'),
  ]);
  add('combo', 'freshTop', { col: date }, [withKey(byCond([{ column: date, op: 'empty' }], 'end'), 'freshTop1'), withKey(sortBy(desc(date)), 'freshTop2')]);
  add('combo', 'stockCleanup', { col: stock, sheet: sh('stockCleanup') }, [
    withKey(byCond([{ column: stock, op: 'eq', value: 0 }], sheetTo(sh('stockCleanup'))), 'stockCleanup1'),
    withKey(sortBy(asc(H('name'))), 'stockCleanup2'),
  ]);
  add('combo', 'stockDeficit', { col: stock, sheet: sh('stockDeficit') }, [
    withKey(sortBy(asc(stock)), 'stockDeficit1'),
    withKey(byCond([{ column: stock, op: 'lt', value: 5 }], sheetTo(sh('stockDeficit')), { copy: true }), 'stockDeficit2'),
  ]);
  add('combo', 'orderList', { col: H('order'), sheet: sh('orderList') }, [
    withKey(byCond([{ column: H('order'), op: 'notEmpty' }], sheetTo(sh('orderList')), { copy: true }), 'orderList1'),
    withKey(sortBy(asc(H('article'))), 'orderList2'),
  ]);
  add('combo', 'noSales', { col: H('expense'), sheet: sh('noSales') }, [
    withKey(
      byCond(
        [
          { column: H('expense'), op: 'empty' },
          { column: H('expense'), op: 'eq', value: 0 },
        ],
        sheetTo(sh('noSales')),
        { copy: true, join: 'or' },
      ),
      'noSales1',
    ),
  ]);
  add('combo', 'clientsClean', { col: H('client'), sheet: sh('clientsClean') }, [
    ['moveDuplicates', { key: H('client'), keep: 'first', to: sheetTo(sh('clientsClean')) }, 'clientsClean1'],
    withKey(sortBy(asc(H('client'))), 'clientsClean2'),
  ]);
  add('combo', 'noContacts', { phone, mail, sheet: sh('noContacts') }, [
    withKey(
      byCond(
        [
          { column: phone, op: 'empty' },
          { column: mail, op: 'empty' },
        ],
        sheetTo(sh('noContacts')),
      ),
      'noContacts1',
    ),
  ]);
  add('combo', 'contactsFirst', { fio: H('fio'), phone, mail }, [['moveColumns', { columns: [H('fio'), phone, mail], target: 'start' }, 'contactsFirst1']]);
  add('combo', 'cityBySurname', { city: H('city'), surname: H('surname') }, [
    withKey(sortBy(asc(H('surname'))), 'cityBySurname1'),
    ['splitByColumn', { column: H('city') }, 'cityBySurname2'],
  ]);
  add('combo', 'managerReport', { manager: H('manager'), sum }, [
    withKey(sortBy(desc(sum)), 'managerReport1'),
    ['splitByColumn', { column: H('manager') }, 'managerReport2'],
  ]);
  add('combo', 'storeNewest', { store: H('store'), date }, [withKey(sortBy(desc(date)), 'storeNewest1'), ['splitByColumn', { column: H('store') }, 'storeNewest2']]);
  for (const n of [5, 10, 20]) {
    const v = { col: sum, n, sheet: t('preset.combo.top.sheet', { n }) };
    add('combo', 'top', v, [
      withKey(sortBy(desc(sum)), 'top1'),
      ['moveRowsToSheet', { rows: [{ from: 2, to: n + 1 }], to: sheetTo(v.sheet), copy: true }, 'top2'],
    ]);
  }
  for (const n of [5, 10]) {
    const v = { col: date, n, sheet: t('preset.combo.oldest.sheet', { n }) };
    add('combo', 'oldest', v, [
      withKey(sortBy(asc(date)), 'oldest1'),
      ['moveRowsToSheet', { rows: [{ from: 2, to: n + 1 }], to: sheetTo(v.sheet), copy: true }, 'oldest2'],
    ]);
  }
  return out;
}

/** Весь каталог: основной набор и рецепты из шаблонов. */
export function catalogRecipes(created = new Date().toISOString()): CatalogEntry[] {
  return build(created);
}

/** Основной набор: появляется при первом запуске и по кнопке «Добавить основной набор». */
export function presetRecipes(created = new Date().toISOString()): Recipe[] {
  return build(created)
    .filter((e) => e.core)
    .map((e) => e.recipe);
}
