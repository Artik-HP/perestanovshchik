// i18n-ok-file: русские слова здесь — грамматика команд, а не текст интерфейса.
//
// Фразы для операций отбора и изменения формы таблицы (ops/pick.ts, ops/reshape.ts).
// Правила вызываются раньше общих: «нечётные строки в конец» иначе стало бы «столбцом нечётные строки».
// Каждое правило требует, чтобы названные столбцы и листы действительно были в книге, —
// поэтому похожая фраза о чём-то другом сюда не попадёт.
import { colToLetters, lettersToCol, quoteSheet } from './address';
import { firstDataRow, targetOf, type ParseContext } from './commands';
import { conceptHeader, NUMBER_WORDS, summable } from './everyday';
import type { OpCall } from './history';
import { headerOf } from './speech';
import { norm, splitList, stemPhrase, unquote } from './words';

type Rule = (s: string, ctx: ParseContext) => OpCall[] | null;

export const DEST = '(?:(?:после|перед)\\s+строк[а-яё]+\\s+\\d+|на\\s+лист\\s+.+|в\\s+лист\\s+.+|в\\s+(?:самое\\s+)?начало|в\\s+(?:самый\\s+)?конец|наверх|вниз)';
export const COLUMN = '(?:столбец|столбц[а-яё]*|колонк[а-яё]*)';
export const NOUN = '(?:строк[а-яё]*|запис[а-яё]*|товар[а-яё]*|позици[а-яё]*|заказ[а-яё]*)';
const COPY = /^(?:скопируй|копируй|скопировать|продублируй)(?:те)?\s+/i;
export const re = (s: string) => new RegExp(s, 'i');

export const count = (s: string): number | null => (/^\d+$/.test(s) ? +s : (NUMBER_WORDS[norm(s)] ?? null));
/** Снимает «скопируй» с начала фразы: глагол решает, копия это или перенос. */
export const verb = (s: string): [boolean, string] => (COPY.test(s) ? [true, s.replace(COPY, '')] : [false, s]);

/** Лист книги по названию из команды (падеж не важен). */
export function sheetOf(raw: string, ctx: ParseContext): string | null {
  const name = unquote(raw.replace(/^лист[а-яё]*\s+/i, ''));
  const exact = ctx.sheets.find((x) => norm(x) === norm(name));
  if (exact) return exact;
  const hits = ctx.sheets.filter((x) => stemPhrase(x) === stemPhrase(name));
  return hits.length === 1 ? hits[0] : null;
}

/** Один столбец: заголовок в любом падеже или буква (буква — только со словом «столбец» или заглавная). */
export function oneColumn(raw: string, ctx: ParseContext): string | null {
  const h = headerOf(raw, ctx);
  if (h) return h;
  const word = re(`^${COLUMN}\\s+`).test(raw.trim());
  const name = unquote(raw.trim().replace(re(`^${COLUMN}\\s+`), ''));
  if (!(word ? /^[a-z]{1,3}$/i : /^[A-Z]{1,3}$/).test(name)) return null;
  const total = Math.max(ctx.headers.length, ctx.cols ?? 0);
  return lettersToCol(name.toUpperCase()) < total ? `#${name.toUpperCase()}` : null;
}

export const MONTH = /^(?:янв|фев|мар|апр|ма[йя]|июн|июл|авг|сен|окт|ноя|дек|січ|лют|бер|кві|тра|чер|лип|сер|вер|жов|лис|гру)[а-яёії]*\.?(?:\s*\d{2,4})?$/i;
export const STORE = /^(?:т|t|маг(?:азин)?\.?\s*№?)\s*\d+$/i;

/** «Янв, Фев и Мар», «с Янв по Дек», «столбцы C–F» → все названные столбцы; null — хотя бы один не нашёлся. */
export function columnList(raw: string, ctx: ParseContext): string[] | null {
  const text = raw.trim().replace(/^все\s+/i, '');
  const prefix = re(`^${COLUMN}\\s+`).exec(text)?.[0] ?? '';
  const body = text.slice(prefix.length);
  const span = /^(?:с|со|от)\s+(.+?)\s+(?:по|до)\s+(.+)$/i.exec(body) ?? /^(«[^»]+»|[^\s,]+)\s*[–—-]\s*(«[^»]+»|[^\s,]+)$/.exec(body);
  if (span) {
    const at = (x: string) => {
      const c = oneColumn(`${prefix}${x}`, ctx);
      if (!c) return -1;
      return c.startsWith('#') && !ctx.headers.includes(c) ? lettersToCol(c.slice(1)) : ctx.headers.indexOf(c);
    };
    const [a, b] = [at(span[1]), at(span[2])];
    if (a >= 0 && b > a) return Array.from({ length: b - a + 1 }, (_, i) => ctx.headers[a + i] || `#${colToLetters(a + i)}`);
  }
  // «по магазину», когда есть столбец «Магазин», — это он один, а не «Т1» и «Т9».
  const single = !/^все\s/i.test(raw.trim()) && /^(?:месяц(?:а|у|ем|е)?|магазин(?:а|у|ом|е)?|точк(?:а|у|е|ой))$/i.test(body) ? oneColumn(body, ctx) : null;
  if (single) return [single];
  // «все месяцы», «магазины Т1…Т9»: столбцы узнаются по самим названиям.
  const kind = /^месяц[а-яё]*$/i.test(body) ? MONTH : /^(?:магазин[а-яё]*|точк[а-яё]*)$/i.test(body) ? STORE : null;
  const alike = kind ? ctx.headers.filter((h) => kind.test(h)) : [];
  if (alike.length > 1) return alike;
  const list = splitList(body).map((x) => oneColumn(`${prefix}${x}`, ctx));
  return list.length && list.every(Boolean) ? (list as string[]) : null;
}

/** «на лист Архив», «в конец» → параметр to; undefined — место не разобрано. */
function destination(text: string, ctx: ParseContext): unknown {
  const to = targetOf(text, ctx);
  return to === null ? undefined : to;
}

/** Копировать можно только на лист: «скопируй … в конец» — не эта команда. */
export function withTo(op: string, params: Record<string, unknown>, copy: boolean, dest: string | undefined, ctx: ParseContext): OpCall[] | null {
  if (dest) {
    const to = destination(dest, ctx);
    if (to === undefined || (copy && !(typeof to === 'object' && to !== null && 'sheet' in to))) return null;
    params.to = to;
  } else if (copy) return null;
  if (copy) params.copy = true;
  return [{ op, params: { sheet: ctx.sheet, ...params } }];
}

// ───────── разделители ─────────

const SEPARATORS: [RegExp, string, string][] = [
  // [слово, чем делить, чем соединять]
  [/^пробел/i, ' ', ' '],
  [/^(?:перенос|нов[а-яё]+\s+строк)/i, '\n', '\n'],
  [/^точк[а-яё]*\s+с\s+запят/i, ';', '; '],
  [/^запят/i, ',', ', '],
  [/^точк/i, '.', '. '],
  [/^(?:дефис|минус|ч[её]рточк)/i, '-', '-'],
  [/^тире/i, '—', ' — '],
  [/^двоеточ/i, ':', ': '],
  [/^(?:слеш|слэш|дроб|кос)/i, '/', '/'],
  [/^(?:нижн|подч[её]рк)/i, '_', '_'],
  [/^(?:вертикальн|палк)/i, '|', ' | '],
  [/^плюс/i, '+', '+'],
  [/^зв[её]здоч/i, '*', '*'],
  [/^слов/i, ' ', ' '],
];

export function separator(raw: string, join: boolean): string | null {
  const text = raw.trim().replace(/^(?:разделител[а-яё]*|знак[а-яё]*|символ[а-яё]*|букв[а-яё]*)\s+/i, '');
  const known = SEPARATORS.find(([r]) => r.test(text));
  if (known) return join ? known[2] : known[1];
  const own = unquote(text);
  // Свой знак — в кавычках или одиночный символ: «по x», «через &».
  return own && (own !== text ? own.length <= 10 : own.length === 1) ? own : null;
}

/** «фамилию» → «Фамилия», «имя» → «Имя»: названия новых столбцов в именительном падеже. */
const title = (s: string) => {
  const x = unquote(s).replace(/ию$/i, 'ия').replace(/([гкхбвдзлмнпрст])у$/i, '$1а');
  return x.charAt(0).toUpperCase() + x.slice(1);
};

// ───────── самые большие и маленькие ─────────

const BIG = 'больш|крупн|наибольш|максимальн|высок';
const SMALL = 'маленьк|мал|наименьш|минимальн|низк|меньш';
/** «дорогих» → цена по убыванию, «старых» → дата по возрастанию. */
export function adjective(word: string, ctx: ParseContext): { column: string; largest: boolean } | null {
  const known: [RegExp, 'price' | 'date', boolean][] = [
    [/^дорог|^дорож|^дороже/i, 'price', true],
    [/^деш[её]в/i, 'price', false],
    [/^(?:нов|свеж|последн|поздн)/i, 'date', true],
    [/^(?:стар|давн|ранн)/i, 'date', false],
  ];
  const hit = known.find(([r]) => r.test(word));
  const column = hit && conceptHeader(hit[1], ctx.headers);
  return hit && column ? { column, largest: hit[2] } : null;
}

const topRows: Rule = (s0, ctx) => {
  const [copy, s] = verb(s0);
  const tail = `(?:\\s+(${DEST}))?$`;
  const make = (n: number | null, column: string | null, largest: boolean, dest: string | undefined) => {
    if (!n || !column || (!dest && !/^топ/i.test(s))) return null;
    const params: Record<string, unknown> = { column, count: n };
    if (!largest) params.which = 'smallest';
    return withTo('moveTopRows', dest ? params : { ...params, to: 'start' }, copy, dest, ctx);
  };
  // «10 самых дорогих товаров на лист Топ», «топ-5 новых», «самый дорогой товар в начало».
  let m = re(`^(топ[\\s-]*)?(?:(\\d+|(?!сам)[а-яё]+)\\s+)?(сам[а-яё]+\\s+)?([а-яё]+)(?:\\s+${NOUN})?${tail}`).exec(s);
  if (m && (m[1] || m[3])) {
    const one = !m[2] && /^самы[йй]\s|^самую\s|^самое\s/i.test(m[3] ?? '');
    const adj = adjective(m[4], ctx);
    if (adj && (m[2] || one)) return make(one ? 1 : count(m[2]), adj.column, adj.largest, m[5]);
  }
  // «10 дорогих товаров на лист Топ» — без «самых», но с числом и словом о цене.
  m = re(`^(\\d+)\\s+((?:дорог|деш[её]в)[а-яё]*)(?:\\s+${NOUN})?${tail}`).exec(s);
  if (m) {
    const adj = adjective(m[2], ctx);
    if (adj) return make(+m[1], adj.column, adj.largest, m[3]);
  }
  // «3 самых больших остатка в начало», «10 товаров с самой низкой ценой на лист Акция».
  m = re(`^(?:топ[\\s-]*)?(\\d+|[а-яё]+)(?:\\s+${NOUN})?(?:\\s+со?)?\\s+(?:сам[а-яё]+\\s+)?(?:(${BIG})|(?:${SMALL}))[а-яё]*\\s+(.+?)${tail}`).exec(s);
  if (m) {
    const r = make(count(m[1]), headerOf(m[3], ctx), !!m[2], m[4]);
    if (r) return r;
  }
  // «топ 5 по остатку на лист Лидеры», «топ 5 по цене по возрастанию».
  m = re(`^топ[\\s-]*(\\d+)(?:\\s+${NOUN})?\\s+по\\s+(.+?)(?:\\s+(по\\s+возрастанию|самые\\s+(?:маленьк|низк|мал|деш[её]в)[а-яё]*|по\\s+убыванию|самые\\s+(?:больш|высок|крупн|дорог)[а-яё]*))?${tail}`).exec(s);
  return m ? make(+m[1], headerOf(m[2], ctx), !/возраст|мал|маленьк|низк|деш/i.test(m[3] ?? ''), m[4]) : null;
};

// ───────── правила ─────────

export const reshapeRules: Rule[] = [
  // «собери все листы в один», «объедини листы Т1 и Т9 на лист Общий», «собери данные со всех листов».
  (s, ctx) => {
    const m =
      /^(?:собери|объедини|соедини|сведи|склей|слей|сложи|сшей)(?:те)?\s+(?:(все)\s+)?листы(?:\s+(?!в\s|на\s|вместе)(.+?))?(?:\s+вместе)?(?:\s+(?:в|на)\s+(?:лист\s+(.+)|(?:один|одну|общ[а-яё]+|нов[а-яё]+|отдельн[а-яё]+|единый|единую)(?:\s+(?:общ[а-яё]+\s+)?(?:лист|таблицу|список))?(?:\s+(«.+»|".+"))?))?$/i.exec(s) ??
      /^(?:собери|сведи|возьми|скопируй)(?:те)?\s+(?:(все)\s+)?(?:данные|строки|товары|всё)\s+(?:со?|из)\s+(?:всех\s+)?листов(?:\s+(.*?))?\s*(?:(?:в|на)\s+(?:лист\s+(.+)|(?:один|одну|общ[а-яё]+|нов[а-яё]+)(?:\s+(?:лист|таблицу))?(?:\s+(«.+»|".+"))?))?$/i.exec(s);
    if (!m) return null;
    const params: Record<string, unknown> = {};
    if (m[2]?.trim()) {
      const list = splitList(m[2]).map((x) => sheetOf(x, ctx));
      if (list.length < 2 || !list.every(Boolean)) return null;
      params.sheets = list;
    }
    const to = m[3] ?? m[4];
    if (to) params.to = unquote(to);
    return [{ op: 'collectSheets', params }];
  },
  // «скопируй лист Склад», «сделай копию листа», «продублируй лист Склад под именем Склад 2», «скопируй таблицу на новый лист».
  (s, ctx) => {
    const m =
      /^(?:(?:скопируй|копируй|продублируй|дублируй|повтори)(?:те)?\s+(?:весь\s+|этот\s+|текущий\s+)?лист|(?:создай\s+|сделай\s+)?(?:копи[яю]|дубликат)\s+(?:этого\s+|текущего\s+)?листа?|(?:создай\s+|сделай\s+)?(?:копи[яю]|дубликат)\s+таблицы)(?:\s+(.+?))?(?:\s+(?:под\s+(?:именем|названием)|с\s+(?:именем|названием)|и\s+назови(?:\s+(?:его|её))?|как)\s+(.+))?$/i.exec(s) ??
      /^(?:скопируй|копируй|продублируй)(?:те)?\s+(?:всю\s+|эту\s+)?таблицу\s+на\s+(?:новый|отдельный)\s+лист()(?:\s+(.+))?$/i.exec(s);
    if (!m) return null;
    const sheet = m[1] ? sheetOf(m[1], ctx) : ctx.sheet;
    if (!sheet) return null;
    return [{ op: 'copySheet', params: m[2] ? { sheet, name: unquote(m[2]) } : { sheet } }];
  },
  // «Цену и Остаток на лист Прайс», «скопируй столбцы Товар и Цена на лист Прайс».
  (s0, ctx) => {
    const [copy, s] = verb(s0);
    const m = /^(.+?)\s+(?:на|в)\s+лист\s+(.+)$/i.exec(s);
    const columns = m && columnList(m[1], ctx);
    if (!columns) return null;
    const to = unquote(m[2]);
    const params: Record<string, unknown> = { sheet: ctx.sheet, columns, to: { sheet: sheetOf(to, ctx) ?? to } };
    if (copy) params.copy = true;
    return [{ op: 'moveColumnsToSheet', params }];
  },
  // «пустые столбцы в конец», «убери пустые столбцы».
  (s) => {
    const m = /^(?:(?:убери|отправь|собери|вынеси)(?:те)?\s+)?(?:все\s+)?пустые\s+(?:столбцы|колонки)(?:\s+(в\s+начало|в\s+(?:самый\s+)?конец|влево|вправо))?$/i.exec(s);
    if (!m) return null;
    return [{ op: 'moveBlankColumns', params: /начало|влево/i.test(m[1] ?? '') ? { to: 'start' } : {} }];
  },
  // «каждую третью строку на лист Проба», «чётные строки в конец», «каждую 10-ю строку».
  (s0, ctx) => {
    const [copy, s] = verb(s0);
    const odd = re(`^(?:все\\s+)?(не)?ч[её]тные\\s+(?:строки|записи)\\s+(${DEST})$`).exec(s);
    if (odd) {
      // Чётность — по номеру строки в таблице, который видит пользователь; первая строка данных под заголовком — вторая.
      const want = odd[1] ? 1 : 0;
      const start = firstDataRow(ctx) % 2 === want ? 1 : 2;
      return withTo('moveEveryNth', { step: 2, start }, copy, odd[2], ctx);
    }
    const half = re(`^строки\\s+через\\s+одну\\s+(${DEST})$`).exec(s);
    if (half) return withTo('moveEveryNth', { step: 2 }, copy, half[1], ctx);
    const m = re(`^кажд[а-яё]+\\s+(?:(\\d+)(?:-?[а-яё]+)?|([а-яё]+))\\s+(?:строк[а-яё]*|запись|товар|позици[а-яё]*)\\s+(${DEST})$`).exec(s);
    if (!m) return null;
    const words = ['перв', 'втор', 'трет', 'четв', 'пят', 'шест', 'седьм', 'восьм', 'девят', 'десят', 'двадцат'];
    const i = m[2] ? words.findIndex((x) => norm(m[2]).startsWith(x)) : -1;
    const step = m[1] ? +m[1] : i === 10 ? 20 : i + 1;
    return step >= 2 ? withTo('moveEveryNth', { step }, copy, m[3], ctx) : null;
  },
  topRows,
  // «строки со словом молоко на лист Молочка», «строки, где есть «чай», в начало», «найди сыр и перенеси …».
  (s0, ctx) => {
    const [copy, s] = verb(s0);
    const m = re(
      `^(?:все\\s+)?(?:${NOUN}\\s*,?\\s+)?(?:со?\\s+(?:слов[а-яё]+|текст[а-яё]*|надпись[а-яё]*|фраз[а-яё]*)|(?:где|в\\s+которых|у\\s+которых)\\s+(?:есть|встречается|написано|упоминается|попадается)(?:\\s+(?:слово|текст|фраза))?|содержащ[а-яё]+(?:\\s+(?:слово|текст))?|про)\\s+(.+?)\\s*,?\\s+(${DEST})$`,
    ).exec(s);
    if (!m) return null;
    const text = unquote(m[1]);
    // «где есть остаток …» — это про столбец, его разберут условия.
    if (!text || headerOf(m[1], ctx)) return null;
    const params: Record<string, unknown> = { text };
    if (text !== m[1].trim()) params.exact = true;
    return withTo('moveRowsByText', params, copy, m[2], ctx);
  },
  // «раздели Товар по пробелу», «раздели ФИО на фамилию, имя и отчество», «разбей Размер по x на 2 столбца».
  (s, ctx) => {
    const v = /^(?:раздели|разбей|разрежь|разнеси|разложи|раскидай)(?:те)?\s+(?:текст\s+(?:в|из)\s+|значения\s+)?(.+)$/i.exec(s);
    if (!v) return null;
    const rest = v[1].replace(/\s+на\s+(?:отдельные\s+|разные\s+)?(?:части|куски|столбцы|колонки)(?=\s+(?:по|через)\s)/i, '').replace(/\s+на\s+(?:отдельные\s+|разные\s+)?(?:части|куски|слова|столбцы|колонки)(?=\s|$)/i, (x) => (/слова/i.test(x) ? ' по словам' : ' по частям'));
    const n = /\s+на\s+(\d+|две|два|три|четыре)\s+(?:част|столбц|колон|слов)[а-яё]*/i.exec(rest);
    const body = n ? rest.replace(n[0], ' ').trim() : rest;
    const by = /^(.+?)\s+(?:по|через)\s+(.+)$/i.exec(body);
    const parts = by && /^частям$/i.test(by[2]);
    const sep = by && !parts ? separator(by[2], false) : null;
    const into = /^(.+?)\s+на\s+(?!лист)(.+)$/i.exec(by ? by[1] : body);
    const column = headerOf(into ? into[1] : by ? by[1] : body, ctx);
    if (!column) return null;
    const params: Record<string, unknown> = { sheet: ctx.sheet, column };
    if (sep) params.separator = sep;
    if (into) {
      const list = into[2].includes(',') || /\s+и\s+/i.test(into[2]) ? into[2].split(/\s*,\s*|\s+и\s+/i) : into[2].split(/\s+/);
      if (list.length < 2) return null;
      params.names = list.map(title);
    } else if (n) params.names = Array.from({ length: count(n[1])! }, (_, i) => `${column} ${i + 1}`);
    else if (!sep && !parts) return null;
    return [{ op: 'splitColumn', params }];
  },
  // «объедини столбцы Товар и Артикул через дефис в столбец Название», «склей фамилию и имя».
  (s, ctx) => {
    const v = /^(?:объедини|соедини|склей|слей|сцепи|сложи\s+вместе)(?:те)?\s+(.+)$/i.exec(s);
    if (!v) return null;
    let body = v[1];
    const params: Record<string, unknown> = { sheet: ctx.sheet };
    const name = /\s+(?:в|и\s+назови)\s+(?:(?:нов[а-яё]+\s+|один\s+|одну\s+)?(?:столбец|колонку)(?:\s+(?!через\s)(.+?))?|(«[^»]+»))(?=\s+через\s|$)/i.exec(body);
    if (name) {
      body = body.replace(name[0], ' ').replace(/\s+/g, ' ').trim();
      if (name[1] ?? name[2]) params.name = unquote(name[1] ?? name[2]);
    }
    const via = /^(.+?)\s+через\s+(.+)$/i.exec(body);
    if (via) {
      const sep = separator(via[2], true);
      if (sep === null) return null;
      params.separator = sep;
      body = via[1];
    }
    const columns = columnList(body, ctx);
    if (!columns || columns.length < 2) return null;
    params.columns = columns;
    return [{ op: 'joinColumns', params }];
  },
  // «разложи список в 3 столбца», «разложи Товар в 4 столбца построчно».
  (s, ctx) => {
    const m = /^(?:разложи|расположи|разбей|раскидай|поставь|разверстай)(?:те)?\s+(?:(?:этот|весь|длинный)\s+)?(?:(список|столбец|колонку)\s*)?(.*?)\s*в\s+(\d+|два|три|четыре|пять|шесть)\s+(?:столбц|колон|ряд)[а-яё]*(?:(\s+(?:построчно|слева\s+направо|по\s+строкам))|\s+сверху\s+вниз)?$/i.exec(s);
    if (!m) return null;
    const sel = ctx.selection;
    const only = sel && sel.c1 === sel.c2 ? sel.c1 : (ctx.cols ?? ctx.headers.length) === 1 ? 0 : -1;
    const column = m[2] ? oneColumn(`${m[1] && !/список/i.test(m[1]) ? 'столбец ' : ''}${m[2]}`, ctx) : only >= 0 ? `#${colToLetters(only)}` : conceptHeader('product', ctx.headers);
    const parts = count(m[3]);
    if (!column || !parts || parts < 2) return null;
    const params: Record<string, unknown> = { sheet: ctx.sheet, column, parts };
    if (m[4]) params.order = 'across';
    return [{ op: 'wrapList', params }];
  },
  // «столбцы Янв, Фев и Мар в строки», «собери столбцы с Янв по Дек в один столбец».
  (s, ctx) => {
    const m = /^(?:(?:преврати|собери|сверни|разверни|поверни|переведи|переложи|сложи)(?:те)?\s+)?(.+?)\s+(?:в\s+(?:строки|один\s+(?:столбец|список)|одну\s+колонку|длинный\s+список)|построчно)$/i.exec(s);
    const columns = m && columnList(m[1], ctx);
    if (!columns || columns.length < 2) return null;
    return [{ op: 'columnsToRows', params: { sheet: ctx.sheet, columns } }];
  },
  // «разверни Магазин в столбцы, значения Остаток», «сводная: товар в строках, магазин в столбцах, остаток в значениях».
  (s, ctx) => {
    let rows: string | undefined;
    let column: string | undefined;
    let values: string | undefined;
    const pivot = /^(?:(?:сделай|построй|создай|собери)\s+)?сводн[а-яё]+(?:\s+таблиц[а-яё]*)?\s*:?\s*(.+)$/i.exec(s);
    if (pivot) {
      const by = /^по\s+(.+?)\s+и\s+(.+?)(?:\s*,?\s+(?:сумма|суммы|значения|считай|из)\s+(.+))?$/i.exec(pivot[1]);
      if (by) [rows, column, values] = [by[1], by[2], by[3]];
      else
        for (const part of pivot[1].split(/\s*,\s*|\s+и\s+/i)) {
          const at = /^(.+?)\s+(?:в|по)\s+(строк[а-яё]*|столбц[а-яё]*|колонк[а-яё]*|значени[а-яё]*|внутри|середин[а-яё]*)$/i.exec(part) ?? /^(строки|столбцы|значения)\s*[:—-]?\s+(.+)$/i.exec(part);
          if (!at) return null;
          const [what, where] = /^(?:строки|столбцы|значения)$/i.test(at[1]) ? [at[2], at[1]] : [at[1], at[2]];
          if (/^строк/i.test(where)) rows = rows ? `${rows}, ${what}` : what;
          else if (/^(?:столбц|колонк)/i.test(where)) column = what;
          else values = what;
        }
    } else {
      const m = /^(?:разверни|разложи|преврати|разнеси|вынеси)(?:те)?\s+(?:значения\s+(?:столбца\s+)?)?(.+?)\s+(?:в|по)\s+(?:отдельные\s+|отдельным\s+)?(?:столбцы|столбцам|колонки|колонкам)(?:\s*,?\s+(?:по|слева)\s+(.+?))?(?:\s*,?\s+(?:а\s+)?(?:внутри|значения|со?\s+значениями|в\s+значениях|покажи)\s+(.+))?$/i.exec(s);
      if (!m) return null;
      [, column, rows, values] = m;
    }
    const col = column && headerOf(column, ctx);
    if (!col) return null;
    const numbers = summable(ctx.headers).filter((h) => h !== col);
    const val = values ? headerOf(values, ctx) : (numbers[0] ?? null);
    const left = rows ? columnList(rows, ctx) : ([conceptHeader('product', ctx.headers) ?? conceptHeader('code', ctx.headers)].filter(Boolean) as string[]);
    if (!val || !left?.length || val === col || left.includes(col) || left.includes(val)) return null;
    return [{ op: 'rowsToColumns', params: { sheet: ctx.sheet, rows: left, column: col, values: val } }];
  },
  // «объедини одинаковые товары, сложив остаток», «сложи остатки одинаковых товаров», «просуммируй остаток по товару».
  (s, ctx) => {
    let key: string | undefined;
    let sum: string | undefined;
    const add = '(?:сложи(?:в|ть)?|суммиру[а-яё]+|просуммир[а-яё]+|сумма|суммой|с\\s+(?:суммой|суммированием|подсч[её]том)|посчита[а-яё]+|складывая)';
    let m = re(`^(?:объедини|сверни|склей|слей|собери|сгруппируй|соедини|сложи)(?:те)?\\s+(?:все\\s+)?(?:одинаков[а-яё]+|повторяющ[а-яё]+|повторы|дубликаты)(?:\\s+(?!по\\s|в\\s|и\\s|${add})(.+?))?(?:\\s+по\\s+(.+?))?(?:\\s+в\\s+одну(?:\\s+строку)?)?(?:\\s*,?\\s+(?:и\\s+|а\\s+)?${add}(?:\\s+(.+))?)?$`).exec(s);
    if (m) {
      // «собери/сгруппируй одинаковые …» без слов о сложении — это «поставь рядом», другая команда.
      if (/^(?:собери|сгруппируй)/i.test(s) && !re(`\\s${add}(?:\\s|$)`).test(s)) return null;
      const noun = m[1] && !/^(?:строк|запис)/i.test(m[1]) ? m[1] : undefined;
      [key, sum] = [m[2] ?? noun, m[3]];
    } else {
      m = re(`^(?:сложи|просуммируй|суммируй|посчитай\\s+сумму)(?:те)?\\s+(.+?)\\s+(?:по\\s+(?:одинаков[а-яё]+\\s+)?|(?:у\\s+)?(?:одинаков[а-яё]+|повторяющ[а-яё]+)\\s+)(.+)$`).exec(s);
      if (!m) return null;
      [sum, key] = [m[1], m[2]];
    }
    const keys = key ? columnList(key, ctx) : ([conceptHeader('code', ctx.headers) ?? conceptHeader('product', ctx.headers)].filter(Boolean) as string[]);
    const sums = sum ? columnList(sum, ctx) : summable(ctx.headers);
    if (!keys?.length || !sums?.length || sums.some((x) => keys.includes(x))) return null;
    return [{ op: 'combineRows', params: { sheet: ctx.sheet, key: keys, sum: sums } }];
  },
  // «таблицу вниз на 3 строки», «вставь 2 пустые строки сверху», «вставь пустой столбец слева».
  (s, ctx) => {
    const m = /^(?:всю\s+|весь\s+)?(?:таблицу|всё)\s+(?:(вниз|вправо)\s+на\s+(\d+)|на\s+(\d+)(?:\s+[а-яё]+)?\s+(вниз|вправо))(?:\s+[а-яё]+)?$/i.exec(s);
    const add = m ? null : /^(?:вставь|добавь)(?:те)?\s+(?:(\d+)\s+)?пуст[а-яё]+\s+(строк|столб|колон)[а-яё]*\s+(?:сверху|вверху|слева|наверх|в\s+начало|перед\s+таблицей)$/i.exec(s);
    if ((!m && !add) || !ctx.rows || !ctx.cols) return null;
    const down = m ? /вниз/i.test(m[1] ?? m[4]) : /^строк/i.test(add![2]);
    const n = m ? +(m[2] ?? m[3]) : +(add![1] ?? 1);
    if (!n) return null;
    const q = quoteSheet(ctx.sheet);
    return [{ op: 'moveRange', params: { from: `${q}!A1:${colToLetters(ctx.cols - 1)}${ctx.rows}`, to: down ? `${q}!A${n + 1}` : `${q}!${colToLetters(n)}1`, mode: 'replace' } }];
  },
  // «сдвинь строки по кругу на 3», «строки по кругу вверх на 2».
  (s, ctx) => {
    const m = /^(?:все\s+)?(?:строки|записи)\s+по\s+кругу(?:\s+(вниз|вверх))?(?:\s+на\s+(\d+)(?:\s+строк[а-яё]*)?)?(?:\s+(вниз|вверх))?$/i.exec(s);
    const first = firstDataRow(ctx);
    const total = (ctx.rows ?? 0) - first + 1;
    if (!m || total < 2) return null;
    const n = +(m[2] ?? 1) % total;
    if (!n) return null;
    const up = /вверх/i.test(m[1] ?? m[3] ?? '');
    const [from, to] = up ? [first, first + n - 1] : [ctx.rows! - n + 1, ctx.rows!];
    return [{ op: 'moveRows', params: { sheet: ctx.sheet, rows: [{ from, to }], target: up ? 'end' : 'start' } }];
  },
];
