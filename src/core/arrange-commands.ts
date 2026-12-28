// i18n-ok-file: русские слова здесь — грамматика команд, а не текст интерфейса.
//
// Фразы для расстановки строк, столбцов и листов (ops/arrange.ts, ops/sheets.ts).
// Стоят раньше остальных правил, поэтому каждое узнаёт только свою фразу: названный столбец обязан
// быть в таблице, а слово, по которому ищется строка, — встречаться в ячейках.
import { parseConditions, type ParseContext } from './commands';
import { conceptHeader, summable } from './everyday';
import type { OpCall } from './history';
import { COLUMN, columnList, count, DEST, MONTH, NOUN, oneColumn, re, separator, sheetOf, STORE, verb, withTo } from './reshape-commands';
import { headerOf } from './speech';
import { norm, splitList, unquote } from './words';

type Rule = (s: string, ctx: ParseContext) => OpCall[] | null;

const ROWS = '(?:строк[а-яё]*|запис[а-яё]*|товар[а-яё]*|позици[а-яё]*|заказ[а-яё]*|таблиц[а-яё]*|данные|список|вс[её])';
const COLS = `(?:${COLUMN}\\s+)?`;
const SORT = '(?:отсортируй|сортируй|упорядочь|расставь|расположи)(?:те)?';
const START = /начало|влево|наверх/i;
const number = (s: string | undefined) => (s === undefined ? null : count(s));
const isNumber = (s: string) => /^\d/.test(s.trim());

/** Слово есть в ячейках таблицы (или взято в кавычки — тогда пользователь уверен) и это не название столбца. */
const inTable = (raw: string, ctx: ParseContext): string | null => {
  const word = unquote(raw);
  if (!word || isNumber(raw)) return null;
  // «Цена» в кавычках — это столбец: так её пишут другие правила и сам пользователь.
  if (word !== raw.trim()) return ctx.headers.some((h) => norm(h) === norm(word)) ? null : word;
  return !headerOf(raw, ctx) && ctx.hasText?.(word) ? word : null;
};

const one = (op: string, ctx: ParseContext, params: Record<string, unknown>): OpCall[] => [{ op, params: { sheet: ctx.sheet, ...params } }];

/** Столбец с товаром или артикулом — то, что остаётся рядом с разложенными числами. */
const naming = (ctx: ParseContext) => [conceptHeader('code', ctx.headers), conceptHeader('product', ctx.headers)].filter((h): h is string => !!h);

/** «между Аней и Борисом» → «Аня», «Борис». */
const nominative = (raw: string): string => {
  const name = unquote(raw);
  if (name !== raw.trim() || /\s/.test(name)) return name;
  const forms: [RegExp, string][] = [[/еем$/i, 'ей'], [/ием$/i, 'ий'], [/ией$/i, 'ия'], [/ей$/i, 'я'], [/ой$/i, 'а'], [/ом$/i, ''], [/ем$/i, 'ь']];
  const hit = /^[А-ЯЁІЇЄҐ][а-яёіїєґ]{3,}$/.test(name) ? forms.find(([r]) => r.test(name)) : undefined;
  return hit ? name.replace(hit[0], hit[1]) : name;
};

const HOW: [RegExp, string][] = [
  [/^средн/i, 'avg'],
  [/^(?:макс|наибольш|сам[а-яё]+\s+(?:больш|высок))/i, 'max'],
  [/^(?:мин|наименьш|сам[а-яё]+\s+(?:маленьк|низк))/i, 'min'],
  [/^(?:колич|числ)/i, 'count'],
  [/^(?:спис|перечисл)/i, 'list'],
];
const howOf = (s: string) => HOW.find(([r]) => r.test(s))?.[1];

/** Одинаковые строки в одну: по каким столбцам, какие значения и что с ними сделать. */
function combine(ctx: ParseContext, key: string, sum: string, how: string): OpCall[] | null {
  const [keys, sums] = [columnList(key, ctx), columnList(sum, ctx)];
  if (!keys?.length || !sums?.length || sums.some((x) => keys.includes(x))) return null;
  return one('combineRows', ctx, { key: keys, sum: sums, how });
}

export const arrangeRules: Rule[] = [
  // ───── строки ─────
  // «перемешай строки», «строки в случайном порядке», «чередуй строки по Категории».
  (s, ctx) => {
    if (
      re(`^(?:перемешай|перетасуй|смешай|перемешать|перетасовать)(?:те)?(?:\\s+(?:все\\s+)?${ROWS})?(?:\\s+(?:в\\s+случайном\\s+порядке|случайно|случайным\\s+образом))?$`).test(s) ||
      re(`^(?:${SORT}\\s+)?(?:все\\s+)?${ROWS}\\s+(?:в\\s+(?:случайном|произвольном)\\s+порядке|случайно|случайным\\s+образом|вперемешку|вразброс)$`).test(s)
    )
      return one('mixRows', ctx, {});
    const m = re(`^(?:чередуй|чередовать|перемежай|перемешай)(?:те)?\\s+(?:(?:все\\s+)?${ROWS}\\s+)?(?:по\\s+)?(?:столбцу\\s+)?(.+?)$`).exec(s) ?? /^(.+?)\s+(?:чередовались|чередуются|чередовать|вперемежку)$/i.exec(s);
    const column = m && oneColumn(m[1], ctx);
    return column ? one('mixRows', ctx, { alternateBy: column }) : null;
  },
  // «10 случайных строк на лист Проверка», «случайные 5 товаров в начало», «случайную строку на лист Приз».
  (s0, ctx) => {
    const [copy, s] = verb(s0);
    const m = re(`^(?:(\\d+|[а-яё]+)\\s+)?случайн[а-яё]+(?:\\s+(\\d+|[а-яё]+))?\\s+${NOUN}\\s+(${DEST})$`).exec(s);
    if (!m) return null;
    const n = m[1] || m[2] ? number(m[1] ?? m[2]) : /^случайную\s/i.test(s) ? 1 : null;
    return n ? withTo('moveRandomRows', { count: n }, copy, m[3], ctx) : null;
  },
  // «строки от Чай до Сок на лист X», «раздел с «Чай» по «Сок» в конец», «всё от Чай до конца на лист X».
  (s0, ctx) => {
    const [copy, s] = verb(s0);
    const row = '(?:строк[а-яё]*\\s+)?(?:со\\s+слов[а-яё]+\\s+|с\\s+текстом\\s+)?';
    const m = re(`^(?:все\\s+)?(?:${NOUN}|раздел|блок|кусок|часть|вс[её])\\s*,?\\s+(?:начиная\\s+)?(?:от|со?)\\s+${row}(.+?)\\s+(?:до|по)\\s+(?:(конца)|${row}(.+?))\\s+(${DEST})$`).exec(s);
    if (!m) return null;
    const from = inTable(m[1], ctx);
    const until = m[2] ? undefined : inTable(m[3], ctx);
    if (!from || until === null) return null;
    return withTo('moveRowsBetween', until === undefined ? { from } : { from, until }, copy, m[4], ctx);
  },
  // «молоко после чая», «строку с молоком перед строкой с чаем», «строку со словом сыр под строку со словом хлеб».
  (s, ctx) => {
    const row = '(?:строк[а-яё]*\\s+(?:со?\\s+(?:слов[а-яё]+\\s+|текстом\\s+)?|где\\s+(?:есть\\s+)?)?)?';
    const m = re(`^${row}(.+?)\\s+(?:сразу\\s+)?(после|за|под|следом\\s+за|рядом\\s+с|перед|над)\\s+${row}(.+)$`).exec(s);
    const [text, near] = m ? [inTable(m[1], ctx), inTable(m[3], ctx)] : [];
    if (!m || !text || !near) return null;
    return one('moveRowsNear', ctx, /^(?:перед|над)/i.test(m[2]) ? { text, near, place: 'before' } : { text, near });
  },
  // «раздай строки поровну на 3 листа», «раздели таблицу на 4 части», «распредели заказы между Аней и Борисом».
  (s0, ctx) => {
    const copy = /^(?:скопируй|копируй)(?:те)?\s/i.test(s0);
    const m = re(`^(?:раздай|раскидай|раздели|распредели|разбей|подели|разложи|разрежь|скопируй|копируй)(?:те)?\\s+(?:все\\s+)?${ROWS}\\s+(.+)$`).exec(s0);
    if (!m) return null;
    let rest = m[1];
    const turn = /(?:^|\s)(?:по\s+очереди|по\s+одно[а-яё]+|через\s+одну)(?=\s|$)/i.test(rest);
    const block = /(?:^|\s)(?:подряд|блоками|кусками)(?=\s|$)/i.test(rest);
    rest = rest.replace(/(?:^|\s)(?:поровну|равномерно|одинаково|примерно|по\s+очереди|по\s+одно[а-яё]+|через\s+одну|подряд|блоками|кусками)(?=\s|$)/gi, ' ').replace(/\s+/g, ' ').trim();
    const n = /^(?:на|по|между)\s+(\d+|[а-яё]+)\s+(?:равн[а-яё]+\s+)?(?:отдельн[а-яё]+\s+)?(?:лист|част|куск|кусоч|человек|людей|людьми|сотрудник|менеджер|групп)[а-яё]*$/i.exec(rest);
    const params: Record<string, unknown> = {};
    if (n) {
      const parts = count(n[1]);
      if (!parts || parts < 2) return null;
      params.parts = parts;
      // «Раздели таблицу на части» — куски подряд; «раздай строки» — по одной, как карты.
      if (block || (!turn && /^(?:раздели|разбей|подели|разрежь)/i.test(s0))) params.by = 'block';
    } else {
      const names = /^между\s+(?:листами\s+)?(.+)$/i.exec(rest);
      const list = names ? splitList(names[1]).map((x) => sheetOf(x, ctx) ?? nominative(x)) : [];
      if (list.length < 2) return null;
      params.names = list;
      if (block) params.by = 'block';
    }
    if (copy) params.copy = true;
    return one('dealRows', ctx, params);
  },
  // «вставь пустую строку между группами по Клиенту», «пустая строка через каждые 5 строк», «отдели клиентов пустой строкой».
  (s, ctx) => {
    const blank = '(?:по\\s+)?(?:одн[а-яё]+\\s+)?пуст[а-яё]+\\s+строк[а-яё]*';
    const every = re(`^(?:(?:вставь|добавь|вставляй|вставить)(?:те)?\\s+)?${blank}\\s+(?:через|после|между)\\s+(?:кажд[а-яё]+\\s+)?(?:(\\d+|[а-яё]+)\\s+)?строк[а-яё]*$`).exec(s);
    if (every) {
      const n = every[1] ? count(every[1]) : 1;
      return n ? one('spaceRows', ctx, { every: n }) : null;
    }
    const m =
      re(`^(?:(?:вставь|добавь|вставляй|вставить)(?:те)?\\s+)?${blank}\\s+(?:между|после)\\s+(?:разн[а-яё]+\\s+|кажд[а-яё]+\\s+|групп[а-яё]+\\s+(?:по\\s+)?)*(.+)$`).exec(s) ??
      re(`^(?:отдели|раздели|разбей|отбей)(?:те)?\\s+(?:групп[а-яё]*\\s+(?:по\\s+)?|разн[а-яё]+\\s+)?(.+?)\\s+(?:друг\\s+от\\s+друга\\s+)?пуст[а-яё]+\\s+строк[а-яё]+$`).exec(s);
    const column = m && oneColumn(m[1], ctx);
    return column ? one('spaceRows', ctx, { column }) : null;
  },

  // ───── столбцы ─────
  // «столбцы как на листе Образец», «расставь столбцы в том же порядке, что и на листе Т1».
  (s, ctx) => {
    const m = re(`^(?:${SORT}\\s+)?(?:порядок\\s+столбцов|все\\s+столбцы|столбцы|колонки)\\s+(?:такой\\s+же\\s*,?\\s+|так\\s+же\\s*,?\\s+|в\\s+том\\s+же\\s+порядке\\s*,?\\s+)?(?:как|что)\\s+(?:и\\s+)?(?:на|в)\\s+лист[а-яё]*\\s+(.+)$`).exec(s);
    const like = m && sheetOf(m[1], ctx);
    return like && like !== ctx.sheet ? one('orderColumnsLike', ctx, { like }) : null;
  },
  // «расставь столбцы по сумме», «отсортируй магазины по сумме по возрастанию».
  (s, ctx) => {
    const m = re(`^(?:${SORT}\\s+)?(?:все\\s+)?(.+?)\\s+по\\s+(?:сумм[а-яё]*|итог[а-яё]*)(?:\\s+(?:столбцов\\s+)?(по\\s+убыванию|по\\s+возрастанию|от\\s+(?:больш|меньш|маленьк)[а-яё]+\\s+к\\s+[а-яё]+))?$`).exec(s);
    if (!m) return null;
    const params: Record<string, unknown> = {};
    if (!/^(?:числовые\s+)?(?:столбцы|колонки)$/i.test(m[1])) {
      const columns = columnList(m[1], ctx);
      if (!columns || columns.length < 2) return null;
      params.columns = columns;
    }
    if (/возраст|от\s+(?:меньш|маленьк)/i.test(m[2] ?? '')) params.descending = false;
    return one('sortColumnsByTotal', ctx, params);
  },
  // «все столбцы со словом Цена в начало», «столбцы, где есть «опт», после Товара», «все цены в конец».
  (s, ctx) => {
    const tail = '(в\\s+(?:самое\\s+)?начало|в\\s+(?:самый\\s+)?конец|влево|вправо|(?:перед|после)\\s+.+)';
    const m = re(`^(?:все\\s+)?(?:столбцы|колонки)\\s*,?\\s+(?:со\\s+слов[а-яё]+|с\\s+текстом|где\\s+(?:есть|встречается)(?:\\s+слово)?|в\\s+названии\\s+которых\\s+(?:есть\\s+)?(?:слово\\s+)?|содержащие(?:\\s+слово)?|про)\\s+(.+?)\\s*,?\\s+${tail}$`).exec(s);
    const all = m ? null : re(`^все\\s+([а-яёіїєґa-z-]{3,})\\s+${tail}$`).exec(s);
    const hit = m ?? all;
    if (!hit) return null;
    const text = unquote(hit[1]);
    if (all) {
      // «все цены в конец»: таких столбцов в таблице должно быть несколько, а слово — не о строках.
      if (re(`^${ROWS}$`).test(text) || /^(?:столбцы|листы|пустые|чётные|четные|нечётные|нечетные)$/i.test(text)) return null;
      const stem = text.toLowerCase().slice(0, Math.max(3, text.length - 2));
      if (ctx.headers.filter((h) => h.toLowerCase().split(/[\s,.(]+/).some((x) => x.startsWith(stem))).length < 2) return null;
    }
    const near = /^(перед|после)\s+(.+)$/i.exec(hit[2]);
    const anchor = near && oneColumn(near[2], ctx);
    if (near && !anchor) return null;
    const target = near ? (/^перед/i.test(near[1]) ? { before: anchor } : { after: anchor }) : START.test(hit[2]) ? 'start' : 'end';
    return one('moveColumnsByText', ctx, { text, target });
  },
  // «значения Телефон 2 под Телефон», «Янв и Фев под Мар».
  (s, ctx) => {
    const m = re(`^(?:допиши\\s+|добавь\\s+)?(?:значения\\s+|данные\\s+)?(?:из\\s+)?(.+?)\\s+под\\s+(.+)$`).exec(s);
    const columns = m && columnList(m[1].replace(/^столбц[а-яё]*\s+/i, 'столбец '), ctx);
    const under = m && oneColumn(m[2], ctx);
    return columns && under && !columns.includes(under) ? one('stackColumns', ctx, { columns, under }) : null;
  },
  // «обменяй значения столбцов Цена и Остаток», «поменяй местами значения Цены и Остатка, где Остаток > 100».
  (s, ctx) => {
    const m = re(`^(?:поменяй|обменяй|поменять|обменять)(?:те)?\\s+(?:местами\\s+)?(?:значения|данные|содержимое)\\s+(?:в\\s+|из\\s+)?${COLS}(.+?)\\s+(?:и|с)\\s+(.+?)(?:\\s+местами)?(?:\\s*,?\\s+(?:в\\s+строках\\s*,?\\s+)?(?:где|если)\\s+(.+))?$`).exec(s);
    const [a, b] = m ? [oneColumn(m[1], ctx), oneColumn(m[2], ctx)] : [];
    if (!m || !a || !b || a === b) return null;
    const where = m[3] ? parseConditions(m[3], ctx) : null;
    if (m[3] && !where) return null;
    return one('swapValues', ctx, { a, b, ...(where && { conditions: where.conds }), ...(where?.join === 'or' && { join: 'or' }) });
  },
  // «сдвинь значения Цены вниз на 1», «столбец Остаток вверх на 2 строки», «данные в столбце Цена на 1 вниз».
  (s, ctx) => {
    const m = re(`^(?:опусти\\s+|подними\\s+)?(?:(?:значения|данные|ячейки)\\s+(?:в\\s+|из\\s+)?${COLS}|(?=${COLUMN}\\s))(.+?)\\s+(?:(вниз|вверх)\\s+на\\s+(\\d+|[а-яё]+)|на\\s+(\\d+|[а-яё]+)(?:\\s+(?:строк|ячее|ячей|клет)[а-яё]*)?\\s+(вниз|вверх))(?:\\s+(?:строк|ячее|ячей|клет)[а-яё]*)?$`).exec(s);
    const n = m && number(m[3] ?? m[4]);
    const columns = m && columnList(m[1], ctx);
    return n && columns ? one('shiftValues', ctx, { columns, by: /вверх/i.test(m![2] ?? m![5]) ? -n : n }) : null;
  },

  // ───── форма таблицы ─────
  // «раздели Размеры по запятой на строки», «каждый размер с новой строки».
  (s, ctx) => {
    const sep = '(?:\\s+(?:по|через)\\s+(.+?))?';
    const lines = '(?:(?:на|по|в)\\s+(?:отдельн[а-яё]+\\s+|разн[а-яё]+\\s+|нов[а-яё]+\\s+|сво[а-яё]+\\s+)?строк[а-яё]*|с\\s+новой\\s+строки)';
    const m =
      re(`^(?:раздели|разбей|разнеси|разложи|раскидай|разверни)(?:те)?\\s+(?:значения\\s+|список\\s+)?(?:(?:в|из)\\s+)?${COLS}(.+?)${sep}\\s+${lines}${sep}$`).exec(s) ??
      re(`^кажд[а-яё]+\\s+(?:значение\\s+|элемент\\s+)?(?:(?:в|из)\\s+)?${COLS}(.+?)${sep}\\s+${lines}$`).exec(s);
    const column = m && oneColumn(m[1], ctx);
    if (!column) return null;
    const by = m[2] ?? m[3];
    const mark = by === undefined ? undefined : separator(by, false);
    return mark === null ? null : one('splitToRows', ctx, mark === undefined ? { column } : { column, separator: mark });
  },
  // «добавь итоги по Клиенту», «промежуточные итоги по Категории, сложив Сумму и Количество».
  (s, ctx) => {
    const m = re(`^(?:(?:добавь|вставь|сделай|посчитай|подведи|покажи|выведи|подбей)(?:те)?\\s+)?(?:промежуточн[а-яё]+\\s+)?итог[а-яё]*\\s+(?:по|под|для|после)\\s+(?:кажд[а-яё]+\\s+|групп[а-яё]*\\s+(?:по\\s+)?)*(.+?)(?:\\s*,?\\s+(?:сложив|сложи|складывая|суммируя|суммируй|посчитай|с\\s+суммой|сумма)\\s+(.+))?$`).exec(s);
    const column = m && oneColumn(m[1], ctx);
    if (!column) return null;
    const sum = m[2] ? columnList(m[2], ctx) : summable(ctx.headers).filter((h) => h !== column);
    return sum?.length && !sum.includes(column) ? one('insertTotals', ctx, { column, sum }) : null;
  },
  // «каждый магазин на отдельный лист», «столбцы Т1 и Т9 по отдельным листам, оставив Товар».
  (s, ctx) => {
    const m = re(`^(?:(?:разложи|разнеси|раскидай|разбей|вынеси)(?:те)?\\s+)?(?:кажд[а-яё]+\\s+(столбец|колонку|магазин|точку|месяц)\\s+(?:на|в)\\s+(?:отдельн[а-яё]+|сво[а-яё]+)\\s+лист(?:\\s*:?\\s+(?!оставив)(.+?))?|(.+?)\\s+по\\s+(?:отдельным\\s+|разным\\s+|своим\\s+)?листам)(?:\\s*,?\\s+(?:оставив|рядом\\s+оставив|вместе\\s+со?)\\s+(.+))?$`).exec(s);
    if (!m) return null;
    const keep = m[4] ? columnList(m[4], ctx) : naming(ctx);
    if (!keep?.length) return null;
    const alike = (r: RegExp) => ctx.headers.filter((h) => r.test(h));
    const said = m[2] ?? m[3];
    let columns: string[] | null;
    if (said) columns = columnList(said, ctx);
    // «Каждый магазин»: если есть столбец «Магазин», это раскладка строк по его значениям, другая команда.
    else if (!/^(?:столбец|колонку)$/i.test(m[1])) columns = headerOf(m[1], ctx) ? null : alike(/^месяц/i.test(m[1]) ? MONTH : STORE);
    else columns = [STORE, MONTH].map(alike).find((l) => l.length > 1) ?? null;
    if (!columns || columns.length < (m[4] ? 1 : 2) || columns.some((c) => keep.includes(c))) return null;
    return one('columnsToSheets', ctx, { columns, keep });
  },
  // «собери размеры в одну ячейку по Артикулу», «средняя цена по товару», «объедини одинаковые по Товару, взяв наибольшее Цена».
  (s, ctx) => {
    const cell = '(?:в\\s+одну\\s+(?:ячейку|клетку)|через\\s+запятую|списком)';
    let m = re(`^(?:собери|перечисли|сведи|объедини)(?:те)?\\s+(?:все\\s+)?(?:значения\\s+)?(.+?)\\s+${cell}\\s+(?:по|для)\\s+(?:каждо[а-яё]+\\s+)?(.+)$`).exec(s);
    if (m) return combine(ctx, m[2], m[1], 'list');
    m = re(`^(?:собери|перечисли|сведи)(?:те)?\\s+(?:все\\s+)?(?:значения\\s+)?(.+?)\\s+(?:по|для)\\s+(?:каждо[а-яё]+\\s+)?(.+?)\\s+${cell}$`).exec(s);
    if (m) return combine(ctx, m[2], m[1], 'list');
    m = re('^(?:объедини|сверни|склей|соедини)(?:те)?\\s+(?:все\\s+)?(?:одинаков[а-яё]+|повторяющ[а-яё]+)(?:\\s+строки)?\\s+по\\s+(.+?)\\s*,?\\s+(?:взяв|оставив|посчитав|показав)\\s+(средн[а-яё]+|наибольш[а-яё]+|максим[а-яё]+|наименьш[а-яё]+|миним[а-яё]+|количеств[а-яё]+|спис[а-яё]+)\\s+(.+)$').exec(s);
    if (m) return combine(ctx, m[1], m[3], howOf(m[2])!);
    m = re('^(?:(?:посчитай|покажи|найди|выведи|вычисли)(?:те)?\\s+)?(средн[а-яё]+|наибольш[а-яё]+|максимальн[а-яё]+|наименьш[а-яё]+|минимальн[а-яё]+)\\s+(.+?)\\s+(?:по|для|у)\\s+(?:каждо[а-яё]+\\s+|каждому\\s+)?(.+)$').exec(s);
    return m ? combine(ctx, m[3], m[2], howOf(m[1])!) : null;
  },

  // ───── листы ─────
  // «поставь листы рядом», «листы Т1 и Т9 бок о бок на лист Сравнение».
  (s, ctx) => {
    const m = /^(?:(?:расположи|собери|положи|покажи|расставь)(?:те)?\s+)?(?:все\s+)?(?:листы|таблицы)(?:\s+(.+?))?\s+(?:рядом|бок\s+о\s+бок)(?:\s+(?:на|в)\s+лист[а-яё]*\s+(.+))?$/i.exec(s);
    if (!m) return null;
    const params: Record<string, unknown> = {};
    if (m[1]) {
      const list = splitList(m[1]).map((x) => sheetOf(x, ctx));
      if (list.length < 2 || !list.every(Boolean)) return null;
      params.sheets = list;
    }
    if (m[2]) params.to = unquote(m[2]);
    return [{ op: 'sheetsSideBySide', params }];
  },
  // «листы по алфавиту», «листы в обратном порядке», «листы в порядке: Итоги, Склад».
  (s, ctx) => {
    const m = re(`^(?:${SORT}\\s+|переверни\\s+)?(?:все\\s+)?листы\\s+(?:(по\\s+(?:алфавиту|названи[а-яё]+|имен[а-яё]+|порядку))|(в\\s+обратном\\s+порядке|наоборот)|в\\s+порядке\\s*:?\\s*(.+))$`).exec(s);
    if (!m) return null;
    if (!m[3]) return [{ op: 'orderSheets', params: { preset: m[1] ? 'alphabetical' : 'reverse' } }];
    const order = splitList(m[3]).map((x) => sheetOf(x, ctx));
    return order.length > 1 && order.every(Boolean) ? [{ op: 'orderSheets', params: { order } }] : null;
  },

  // ───── новые возможности прежних действий ─────
  // «скопируй строки по листам по Статусу» — раскладка, при которой исходная таблица остаётся.
  (s, ctx) => {
    const m = re(`^(?:скопируй|копируй)(?:те)?\\s+${ROWS}\\s+по\\s+(?:отдельным\\s+)?листам\\s+по\\s+(.+)$`).exec(s);
    const column = m && oneColumn(m[1], ctx);
    return column ? one('splitByColumn', ctx, { column, copy: true }) : null;
  },
  // «отсортируй по длине Комментария», «отсортируй по Месяцу по календарю», «отсортируй по дням недели».
  (s, ctx) => {
    const v = re(`^${SORT}\\s+(?:${ROWS}\\s+)?по\\s+(.+?)(?:\\s+(по\\s+убыванию|по\\s+возрастанию))?$`).exec(s);
    if (!v) return null;
    const length = /^длине\s+(?:текста\s+)?(?:в\s+)?(.+)$/i.exec(v[1]);
    const calendar = /^(.+?)\s+(?:по|в\s+порядке)\s+(?:календар[а-яё]+|порядку\s+месяцев|дням\s+недели|месяцев|дней\s+недели)$/i.exec(v[1]);
    const said = length ?? calendar;
    const column = said && oneColumn(said[1], ctx);
    return column ? one('sortRows', ctx, { keys: [{ column, descending: /убыв/i.test(v[2] ?? ''), as: length ? 'length' : 'calendar' }] }) : null;
  },
  // «заполни пустые в столбце Клиент значением снизу», «заполни пустые слева».
  (s, ctx) => {
    const m = /^(?:заполни|заполнить|протяни|протянуть|растяни|размножь)(?:те)?\s+(.+)$/i.exec(s);
    if (!m) return null;
    const up = /(?:(?:значени[ея]м?|данными)\s+)?(?:снизу|вверх|из\s+ячейки\s+ниже|ниже|следующим\s+значением)(?=\s|$)/i;
    const right = /(?:(?:значени[ея]м?|данными)\s+)?(?:слева|вправо|из\s+ячейки\s+слева)(?=\s|$)/i;
    const dir = up.test(m[1]) ? up : right.test(m[1]) ? right : null;
    if (!dir) return null;
    const rest = m[1].replace(dir, ' ').replace(/(?:^|\s)(?:пустые\s+ячейки|пустые|пропуски|пустоты|значения)(?=\s|$)/gi, ' ').replace(/\s+/g, ' ').trim();
    const columns = rest ? columnList(rest.replace(/^(?:в|по|для)\s+/i, ''), ctx) : undefined;
    return columns === null ? null : one('fillDown', ctx, { ...(columns && { columns }), direction: dir === up ? 'up' : 'right' });
  },
];
