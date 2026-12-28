// i18n-ok-file: встроенный разборщик команд — русские слова здесь часть грамматики, а не текст интерфейса.
//
// Встроенный разборщик команд: короткий текст обычными словами → вызовы операций каталога.
// Работает мгновенно и без интернета. Правила жёсткие: если фраза не подошла ни под один шаблон,
// команда считается непонятой (её отдадут ИИ, а без ИИ покажут ближайший пример).
//
// Названия столбцов передаются операциям как есть: операция сама найдёт столбец по заголовку
// или букве и, если столбцов с таким названием несколько или есть только похожий, вернёт
// варианты для одного уточняющего вопроса.
import { colToLetters, lettersToCol, parseSheetRange, quoteSheet, rectToA1 } from './address';
import type { OpCall } from './history';
import type { CondOp, Condition } from './condition-schema';
import { shopAction } from './shop-commands';
import { parseTransfer, type ParsedTransfer } from './free-transfer';
import { partOfHeader, dropLinks, dropSlangVerb, NUMBER_WORDS, fixTypos, plainWords, realHeaders } from './everyday';
import { arrangeRules } from './arrange-commands';
import { reshapeRules } from './reshape-commands';
import { rephrase } from './speech';
import { looseKey, norm, splitList, stem, stemPhrase, unquote } from './words';

/** Открытый файл для команд, где названы другие файлы («из магазина Т1 в магазин Т9»). */
export interface ParseDoc {
  id: string;
  name: string;
  /** Файл, в котором стоит пользователь. */
  current?: boolean;
  sheets: { name: string; rows: number; cols: number; headers: string[] }[];
}

export interface ParseContext {
  /** Все открытые файлы; не указано — только текущий (его листы в sheets). */
  docs?: ParseDoc[];
  /** Текущий лист — на нём выполняются команды без явного листа. */
  sheet: string;
  /** Заголовки текущего листа ('' — пустая ячейка заголовка); [] — строки заголовков нет. */
  headers: string[];
  sheets: string[];
  /** Размер текущего листа (для «первой/последней строки» и сдвигов «на N»). */
  rows?: number;
  cols?: number;
  /** Выделение в таблице (с нуля) — для слов «выделенное», «выделенные строки/столбцы». */
  selection?: { r1: number; c1: number; r2: number; c2: number };
  /** Значение, которое есть в таблице: «оплаченные» → Статус = «оплачен»; null — такого нет или оно в нескольких столбцах. */
  findValue?: (word: string) => { column: string; value: string } | null;
  /** Есть ли строки с таким словом — чтобы «молоко на лист Молочка» не выдумывало условие. */
  hasText?: (text: string) => boolean;
}

export type ParseResult =
  | { kind: 'calls'; calls: OpCall[] }
  /** Перенос значений между разными файлами: выполняет сервис (одной командой её не записать). */
  | { kind: 'transfer'; transfer: ParsedTransfer }
  | { kind: 'recipe'; name: string }
  | { kind: 'unknown' };

// ───────── нормализация ─────────

const COLUMN_WORD = /^(?:столбц[а-яёa-z0-9_]*|столбец|колонк[а-яёa-z0-9_]*|пол[еяю]м?)\s+/i;

/**
 * Название столбца из команды → ссылка для операции.
 * Точное совпадение с заголовком — заголовок; буква без такого заголовка — «#C»;
 * совпадение по основе слова («после Количества») — заголовок; иначе — как написано.
 */
function columnRef(raw: string, ctx: ParseContext): string {
  const name = unquote(raw.replace(COLUMN_WORD, ''));
  const n = norm(name);
  const exact = ctx.headers.filter((h) => h && norm(h) === n);
  if (exact.length) return exact[0];
  if (/^[a-z]{1,3}$/i.test(name)) return `#${name.toUpperCase()}`;
  const st = stemPhrase(name);
  const byStem = ctx.headers.filter((h) => h && stemPhrase(h) === st);
  if (byStem.length === 1) return byStem[0];
  const loose = byStem.length ? [] : ctx.headers.filter((h) => h && looseKey(h) === looseKey(name));
  if (loose.length === 1) return loose[0];
  return name;
}

// ───────── части команд ─────────

/** «5», «5-10», «с 5 по 10», «5, 7 и 9–12» → номера строк (с единицы) для moveRows. */
export function rowSpecs(s: string): (number | { from: number; to: number })[] | null {
  const out: (number | { from: number; to: number })[] = [];
  for (const part of s.split(/\s*(?:,|\s+и\s+)\s*/i)) {
    const m = /^(?:с\s+)?(\d+)(?:\s*(?:-|–|—|по|до)\s*(\d+))?$/i.exec(part.trim());
    if (!m) return null;
    out.push(m[2] ? { from: +m[1], to: +m[2] } : +m[1]);
  }
  return out.length ? out : null;
}

const firstRow = (specs: (number | { from: number; to: number })[]) =>
  Math.min(...specs.map((x) => (typeof x === 'number' ? x : Math.min(x.from, x.to))));

const START = /^(?:в\s+(?:самое\s+)?начало|наверх|в\s+самый\s+верх|в\s+верх|первыми?|влево)$/i;
const END = /^(?:в\s+(?:самый\s+)?конец|вниз|в\s+самый\s+низ|в\s+низ|последними?|вправо)$/i;

/** «на лист Архив», «в конец» → куда перенести строки; '' → undefined (по умолчанию); не разобрано → null. */
export function targetOf(text: string, ctx: ParseContext): { sheet: string } | { before: number } | { after: number } | 'start' | 'end' | undefined | null {
  const t = text.trim();
  if (!t) return undefined;
  if (START.test(t)) return 'start';
  if (END.test(t)) return 'end';
  const row = /^(перед|после|за)\s+строк[а-яё]+\s+(\d+)$/i.exec(t);
  if (row) return /^перед/i.test(row[1]) ? { before: +row[2] } : { after: +row[2] };
  const m = /^(?:на|в)\s+лист[а-яё]*\s+(.+)$/i.exec(t);
  const name = m ? unquote(m[1]) : '';
  return name ? { sheet: ctx.sheets.find((x) => norm(x) === norm(name)) ?? name } : null;
}

/** Адрес диапазона «B2:D20», «Лист2!F5» → текст для операции (лист по умолчанию — текущий). */
function rangeArg(s: string, ctx: ParseContext): string | null {
  const p = parseSheetRange(s.trim());
  if (!p) return null;
  return `${quoteSheet(p.sheet ?? ctx.sheet)}!${rectToA1(p.rect)}`;
}

function cellArg(s: string): string | null {
  const p = parseSheetRange(s.trim());
  if (!p) return null;
  const cell = `${colToLetters(p.rect.c1)}${p.rect.r1 + 1}`;
  return p.sheet ? `${quoteSheet(p.sheet)}!${cell}` : cell;
}

const OPS: [RegExp, CondOp][] = [
  [/^(?:!=|<>|≠|не\s+равн[оаы]?|не\s+равен)$/i, 'ne'],
  [/^(?:>=|≥|не\s+меньше)$/i, 'ge'],
  [/^(?:<=|≤|не\s+больше)$/i, 'le'],
  [/^(?:==?|равн[оаы]?|равен|это)$/i, 'eq'],
  [/^(?:>|больше|свыше)$/i, 'gt'],
  [/^(?:<|меньше)$/i, 'lt'],
  [/^(?:не\s+содерж[а-яё]*|не\s+включа[а-яё]*)$/i, 'notContains'],
  [/^(?:содержит|содержат|включает)$/i, 'contains'],
  [/^(?:начина[а-яё]*\s+(?:с|со|на))$/i, 'startsWith'],
  [/^(?:(?:за|о)канчива[а-яё]*\s+на)$/i, 'endsWith'],
  [/^(?:не\s+пуст[а-яёa-z0-9_]*|непуст[а-яёa-z0-9_]*|заполнен[а-яёa-z0-9_]*)$/i, 'notEmpty'],
  [/^(?:пуст[а-яёa-z0-9_]*|не\s+заполнен[а-яёa-z0-9_]*)$/i, 'empty'],
];
// Знак сравнения может стоять вплотную («Остаток=0»), слово — только отдельным словом
// (иначе «равн» нашлось бы внутри заголовка «Сравнение»). Двухсимвольные знаки — раньше
// односимвольных, «не меньше» — раньше «меньше».
const OP_RE =
  /\s*(!=|<>|>=|<=|==|≠|≥|≤|=|>|<)\s*|\s+(не\s+равн[оаы]?|не\s+равен|не\s+меньше|не\s+больше|не\s+содерж[а-яё]*|не\s+включа[а-яё]*|равн[оаы]?|равен|больше|свыше|меньше|содержит|содержат|включает|начина[а-яё]*\s+(?:с|со|на)|(?:за|о)канчива[а-яё]*\s+на|не\s+пуст[а-яё]*|непуст[а-яё]*|не\s+заполнен[а-яё]*|заполнен[а-яё]*|пуст[а-яё]*)(?:\s+|$)/i;

/** «больше или равно» → «≥», «меньше или равно» → «≤»: иначе «или» разделило бы условие на два. */
const foldOrEqual = (s: string) =>
  s.replace(/\s+больше\s+или\s+равн[а-яё]*\s+/ig, ' ≥ ').replace(/\s+меньше\s+или\s+равн[а-яё]*\s+/ig, ' ≤ ');

function condition(s: string, ctx: ParseContext): { column: string; op: CondOp; value?: string } | null {
  const advanced=/^(.+?)\s+(является числом|число|текст|формула|ошибка|дубликат|уникально|между|в списке|не в списке|по маске|по шаблону|в периоде|равно столбцу|не равно столбцу)(?:\s+(.+))?$/i.exec(s);
  if(advanced){
    const map:Record<string,CondOp>={'является числом':'number',число:'number',текст:'text',формула:'formula',ошибка:'error',дубликат:'duplicate',уникально:'unique',
      между:'between','в списке':'inList','не в списке':'notInList','по маске':'mask','по шаблону':'regex','в периоде':'period','равно столбцу':'sameColumn','не равно столбцу':'differentColumn'};
    const op=map[norm(advanced[2])];
    const input=unquote(advanced[3]??'');
    return {column:columnRef(advanced[1],ctx),op,value:op==='between'||op==='period'?input.replace('..',';'):op==='inList'||op==='notInList'?input.replace(/,\s*/g,';'):input||undefined};
  }
  const m = OP_RE.exec(s);
  if (!m || m.index === 0) return null;
  const column = columnRef(s.slice(0, m.index), ctx);
  const opWord = norm(m[1] ?? m[2]);
  const op = OPS.find(([re]) => re.test(opWord))?.[1];
  if (!op) return null;
  const value = unquote(s.slice(m.index + m[0].length));
  if (op === 'empty' || op === 'notEmpty') return value ? null : { column, op };
  // «больше 100 но меньше 500»: второе условие не разобрано — молча сравнивать с таким текстом нельзя.
  if (/^(?:gt|lt|ge|le)$/.test(op) && /\s(?:но|а)\s|[<>=]/i.test(value) && !/^[«"]/.test(s.slice(m.index + m[0].length).trim())) return null;
  return { column, op, value };
}

// ───────── позиции ─────────

const ORDINAL = /^(перв|втор|трет|четв[её]рт|пят|шест|седьм|восьм|девят|десят)[а-яё]*$/i;
const ORDINAL_STEMS = ['перв', 'втор', 'трет', 'четв', 'пят', 'шест', 'седьм', 'восьм', 'девят', 'десят'];

/** «вторым», «третьей» → 2, 3; иначе null. */
function ordinal(word: string): number | null {
  const m = ORDINAL.exec(word.trim());
  if (!m) return null;
  const st = norm(m[1]).replace('четверт', 'четв');
  const i = ORDINAL_STEMS.indexOf(st);
  return i >= 0 ? i + 1 : null;
}

/** Текущий номер столбца (с нуля) по ссылке из columnRef; -1 — неизвестен. */
function colIndex(ref: string, ctx: ParseContext): number {
  if (/^#[A-Z]{1,3}$/.test(ref)) return lettersToCol(ref.slice(1));
  return ctx.headers.indexOf(ref);
}

const colCount = (ctx: ParseContext) => Math.max(ctx.headers.length, ctx.cols ?? 0);

/**
 * Цель moveColumns, чтобы столбец ref встал на место pos (с единицы).
 * Встаёт левее — «перед» тем, кто сейчас на этом месте; правее — «после» него.
 */
function columnToPosition(ref: string, pos: number, ctx: ParseContext): unknown {
  const n = colCount(ctx);
  if (pos <= 1) return 'start';
  if (n && pos >= n) return 'end';
  const p = pos - 1;
  const i = colIndex(ref, ctx);
  const L = (c: number) => `#${colToLetters(c)}`;
  if (i < 0 || i > p) return { before: L(p) };
  if (i < p) return { after: L(p) };
  return { before: L(p + 1) }; // уже на этом месте — перемещение ничего не изменит
}

/** Номер первой строки данных (с единицы): под заголовком, если он есть. */
export const firstDataRow = (ctx: ParseContext) => (ctx.headers.length ? 2 : 1);

const SHIFT_COL = /^(.+?)\s+(?:(влево|левее|вправо|правее)(?:\s+на\s+(\d+)(?:\s+[а-яё]+)?)?|на\s+(\d+)(?:\s+[а-яё]+)?\s+(влево|левее|вправо|правее))$/i;
const SHIFT_ROW = /^(?:строк[аиу]?|ряд[а-яё]*)\s+(.+?)\s+(?:(вверх|выше|вниз|ниже)(?:\s+на\s+(\d+)(?:\s+[а-яё]+)?)?|на\s+(\d+)(?:\s+[а-яё]+)?\s+(вверх|выше|вниз|ниже))$/i;

/** «первую строку», «последнюю строку» → «строку N» (нужен размер листа). */
function rowWords(s: string, ctx: ParseContext): string {
  return s
    .replace(/^(?:перв|верхн)[а-яё]*\s+строк[а-яё]*/i, `строку ${firstDataRow(ctx)}`)
    .replace(/^(?:последн|нижн)[а-яё]*\s+строк[а-яё]*/i, (w) => (ctx.rows ? `строку ${ctx.rows}` : w));
}

/**
 * «выделенное» → адрес выделения, «выделенные строки» → «строки 3-7», «выделенные столбцы» →
 * «столбцы B, C». Без выделения слова остаются — команда не будет понята.
 */
function selectionWords(s: string, ctx: ParseContext): string {
  const r = ctx.selection;
  if (!r) return s;
  const r2 = Math.min(r.r2, Math.max((ctx.rows ?? r.r2 + 1) - 1, r.r1));
  const c2 = Math.min(r.c2, Math.max(colCount(ctx) - 1, r.c1));
  const cols = Array.from({ length: c2 - r.c1 + 1 }, (_, i) => colToLetters(r.c1 + i));
  return s
    .replace(/(^|\s)выделенн[а-яё]*\s+(?:строк[а-яё]*|ряд[а-яё]*)(?=\s|$)/ig, `$1строки ${r.r1 + 1}-${r2 + 1}`)
    .replace(/(^|\s)выделенн[а-яё]*\s+(?:столбец|столбц[а-яё]*|колонк[а-яё]*)(?=\s|$)/ig, `$1столбцы ${cols.join(', ')}`)
    .replace(/(^|\s)(?:выделенн[а-яё]*(?:\s+(?:диапазон|ячейк[а-яё]*|област[а-яё]*))?|выделение)(?=\s|$)/ig, `$1${rectToA1({ r1: r.r1, c1: r.c1, r2, c2 })}`);
}

// ───────── шаблоны команд ─────────

const VERB =
  /^(?:пожалуйста,?\s+)?(?:перенеси(?:те)?|перенести|перемести(?:те)?|переместить|передвинь(?:те)?|передвинуть|сдвинь(?:те)?|сдвинуть|поставь(?:те)?|поставить|помести(?:те)?|поместить|двигай|отправь(?:те)?|отправить|переложи(?:те)?|переложить|перекинь(?:те)?|перекинуть|подвинь(?:те)?|подвинуть|перетащи(?:те)?|перетащить|закинь(?:те)?|закинуть|смести(?:те)?|сместить)\s+/i;

type Rule = (s: string, ctx: ParseContext, raw: string) => OpCall[] | null;

/** Лист по названию из команды: точное имя, затем по основе слова; null — такого листа нет. */
function sheetRef(raw: string, ctx: ParseContext): string | null {
  const name = unquote(raw.replace(/^лист[а-яё]*\s+/i, ''));
  const exact = ctx.sheets.find((n) => norm(n) === norm(name));
  if (exact) return exact;
  const byStem = ctx.sheets.filter((n) => stemPhrase(n) === stemPhrase(name));
  return byStem.length === 1 ? byStem[0] : null;
}

/** «Остаток = 0 и Статус пусто» → условия и способ объединения; null — часть не разобрана. */
export function parseConditions(text: string, ctx: ParseContext): { conds: Condition[]; join: 'and' | 'or' } | null {
  const parts = [''];
  for (const [i, span] of text.split(/(«[^»]*»|"[^"]*"|'[^']*')/).entries()) {
    const clauses = i % 2 ? [span] : foldOrEqual(span).split(/\s+(и|или)\s+/i);
    parts[parts.length - 1] += clauses[0];
    parts.push(...clauses.slice(1));
  }
  const conds: Condition[] = [];
  let join: 'and' | 'or' | undefined;
  for (let i = 0; i < parts.length; i += 2) {
    const c = condition(parts[i].trim(), ctx);
    if (!c) return null;
    conds.push(c);
    if (parts[i + 1]) {
      const operator = parts[i + 1].toLowerCase() === 'или' ? 'or' : 'and';
      if (join && join !== operator) return null;
      join = operator;
    }
  }
  return { conds, join: join ?? 'and' };
}


// Пометки в конце команд переноса: «только в пустые ячейки», «с заменой», «и добавь недостающие строки».
const FLAG_ALL = /\s*,?\s*(?:с\s+заменой|заменяя(?:\s+занятые)?|перезаписывая|поверх\s+(?:имеющихся|занятых))(?=\s|,|$)/i;
const FLAG_EMPTY = /\s*,?\s*(?:только\s+)?(?:в\s+пустые(?:\s+ячейки)?|туда,?\s+где\s+(?:пусто|пустая\s+ячейка|пустые\s+ячейки))(?=\s|,|$)/i;

const COPY_VERB = /^(?:пожалуйста,?\s+)?(?:скопируй(?:те)?|копируй|скопировать|продублируй|подтяни|подставь(?:те)?|заполни(?:те)?|заполнить)\s/i;

/** Начало фразы, по которому видно, что речь не о названии столбца. */
const NOT_COLUMN = /^(?:все\s+)?(?:строк[а-яё]*|записи|товары|заказы|позиции|листы?)\s|^(?:все|пустые|первые|последние|[а-яё]+(?:ый|ий|ой|яя|ая))\s+(?:\S+\s+)?(?:столбц|столбец|колонк|строк)/i;

const rules: Rule[] = [
  // ───── перенос между таблицами по ключу — отдельный разбор «по смыслу» (free-transfer.ts), он вызывается раньше правил ─────
  // Из столбца в столбец: «значения из столбца Приход в столбец Продажа только в пустые ячейки».
  (s, ctx, raw) => {
    let rest = s.replace(/^(?:пожалуйста,?\s+)?(?:скопируй(?:те)?|копируй|скопировать|продублируй)\s+/i, '');
    let fill: 'empty' | 'all' = 'empty';
    if (FLAG_ALL.test(rest)) {
      rest = rest.replace(FLAG_ALL, ' ');
      fill = 'all';
    }
    rest = rest.replace(FLAG_EMPTY, ' ').trim();
    let where: ReturnType<typeof parseConditions> = null;
    const w = /^(.*?)\s+(?:где|если|для\s+строк,?\s+где)\s+(.+)$/i.exec(rest);
    if (w) {
      where = parseConditions(w[2], ctx);
      if (!where) return null;
      rest = w[1];
    }
    const m = /^(?:(?:значения|данные|цифры)\s+(?:из\s+)?|(?:из|с)\s+)(?:столбец|столбц[а-яё]*|колонк[а-яё]*)\s+(.+?)\s+(?:в|на)\s+(?:столбец|столбц[а-яё]*|колонк[а-яё]*)\s+(.+)$/i.exec(rest);
    if (!m) return null;
    const params: Record<string, unknown> = { sheet: ctx.sheet, from: columnRef(m[1], ctx), to: columnRef(m[2], ctx) };
    if (fill === 'all') params.fill = 'all';
    if (COPY_VERB.test(`${raw} `)) params.copy = true;
    if (where) {
      params.conditions = where.conds;
      if (where.join === 'or') params.join = 'or';
    }
    return [{ op: 'moveValuesBetweenColumns', params }];
  },
  // Пустые ячейки вверх: «убери пустые ячейки в столбце Приход», «значения столбца Приход вверх».
  (s, ctx) => {
    const m =
      /^(?:убери(?:те)?|убрать|удали(?:те)?|удалить|схлопни(?:те)?|сожми(?:те)?)\s+(?:все\s+)?(?:пустые\s+ячейки|пропуски)(?:\s+(?:в|из)\s+(?:столбец|столбц[а-яё]*|колонк[а-яё]*)\s+(.+?))?(?:\s+(?:сдвигом\s+)?вверх)?$/i.exec(s) ??
      /^значения\s+(?:в\s+)?(?:столбец|столбц[а-яё]*|колонк[а-яё]*)\s+(.+?)\s+вверх$/i.exec(s);
    if (!m) return null;
    const params: Record<string, unknown> = { sheet: ctx.sheet };
    if (m[1]) params.columns = splitList(m[1]).map((c) => columnRef(c, ctx));
    return [{ op: 'packColumn', params }];
  },
  // Группировка: «сгруппируй строки по Категории».
  (s, ctx) => {
    const m = /^(?:сгруппируй(?:те)?|сгруппировать|собери(?:те)?|собрать)\s+(?:(?:одинаковые|похожие)\s+)?(?:(?:строки|записи|товары|позиции|данные)\s+)?по\s+(?:столбцу\s+)?(.+)$/i.exec(s);
    if (!m) return null;
    return [{ op: 'groupRows', params: { sheet: ctx.sheet, column: columnRef(m[1], ctx) } }];
  },
  // Раскладка по листам: «разложи строки по листам по Статусу».
  (s, ctx) => {
    const m = /^(?:разложи(?:те)?|разложить|раздели(?:те)?|разделить|разбей(?:те)?|разбить|распредели(?:те)?)\s+(?:(?:строки|таблицу|данные|записи)\s+)?по\s+(?:отдельным\s+)?листам\s+по\s+(?:столбцу\s+)?(.+?)(?:\s+с\s+(?:префиксом|началом)\s+(.+))?$/i.exec(s);
    if (!m) return null;
    const params: Record<string, unknown> = { sheet: ctx.sheet, column: columnRef(m[1], ctx) };
    if (m[2]) params.prefix = unquote(m[2]);
    return [{ op: 'splitByColumn', params }];
  },
  // Сравнение со списком другого листа: «строки где Товар нет на листе Склад на лист Новые».
  (s, ctx) => {
    const m = /^(скопируй(?:те)?\s+|скопировать\s+|копируй\s+)?(?:все\s+)?(?:строк[аиу]?|записи)\s*,?\s+(?:где|в\s+которых|у\s+которых|если)\s+(.+?)\s+(нет|отсутствует|есть|присутствует)\s+(?:в|на)\s+(?:лист[а-яё]*\s+)?(.+?)\s+(на\s+лист|в\s+лист|в\s+(?:самое\s+)?начало|в\s+(?:самый\s+)?конец|наверх|вниз)\s*(.*)$/i.exec(s);
    if (!m) return null;
    const other = sheetRef(m[4], ctx);
    if (!other || other === ctx.sheet) return null;
    let to: unknown;
    if (/лист/i.test(m[5])) {
      const name = unquote(m[6]);
      if (!name) return null;
      to = { sheet: ctx.sheets.find((x) => norm(x) === norm(name)) ?? name };
    } else {
      if (m[6]) return null;
      to = START.test(m[5]) ? 'start' : 'end';
    }
    const params: Record<string, unknown> = { sheet: ctx.sheet, key: columnRef(m[2], ctx), other, when: /нет|отсутств/i.test(m[3]) ? 'absent' : 'present', to };
    if (m[1]) params.copy = true;
    return [{ op: 'moveRowsByKey', params }];
  },
  // Порядок как на другом листе: «расставь строки как на листе Т1 по Артикулу».
  (s, ctx) => {
    const m = /^(?:расставь(?:те)?|упорядочь(?:те)?|отсортируй(?:те)?|расположи(?:те)?|сортируй(?:те)?)\s+(?:(?:строки|товары|позиции|таблицу)\s+)?(?:как\s+(?:на|в)\s+лист[а-яё]*|в\s+том\s+же\s+порядке,?\s+что\s+(?:и\s+)?(?:на|в)\s+лист[а-яё]*|в\s+порядке\s+листа|по\s+образцу\s+листа)\s+(.+?)\s+по\s+(?:столбцу\s+)?(.+)$/i.exec(s);
    if (!m) return null;
    const like = sheetRef(m[1], ctx);
    if (!like || like === ctx.sheet) return null;
    return [{ op: 'orderRowsLike', params: { sheet: ctx.sheet, key: columnRef(m[2], ctx), like } }];
  },
  // Дописать строки: «допиши строки из листа Архив», «добавь строки из листа Т1 в лист Т9 без повторов по Артикулу».
  (s, ctx) => {
    const m = /^(?:допиши|дописать|добавь|добавить|дополни)(?:те)?\s+(?:все\s+)?(?:строки|записи|данные)\s+(?:из|с)\s+лист[а-яё]*\s+(.+?)(?:\s+(?:в|на)\s+(?:конец\s+)?лист[а-яё]*\s+(.+?))?(?:\s+без\s+(?:повторов|дублей|дубликатов)\s+по\s+(?:столбцу\s+)?(.+?))?$/i.exec(s);
    if (!m) return null;
    const from = sheetRef(m[1], ctx);
    const to = m[2] ? sheetRef(m[2], ctx) : ctx.sheet;
    if (!from || !to || from === to) return null;
    const params: Record<string, unknown> = { sheet: to, from };
    if (m[3]) params.uniqueBy = unquote(m[3]);
    return [{ op: 'appendRows', params }];
  },
  // Дубликаты: «перенеси дубликаты по Артикулу на лист Повторы», «повторяющиеся строки в конец».
  (s0, ctx, raw) => {
    // «…, оставив последние» может стоять до и после места назначения — вынимаем эту пометку заранее.
    const keepM = /\s*,?\s+(?:оставив|оставь|оставляя)\s+(перв[а-яё]*|последн[а-яё]*|свеж[а-яё]*|нов[а-яё]*)/i.exec(s0);
    const s = keepM ? s0.replace(keepM[0], '').trim() : s0;
    const m = /^(?:(?:перенеси|вынеси|отправь|убери|скопируй|собери|выбери|отбери)(?:те)?\s+)?(?:все\s+)?(?:дубликаты|дубли|повторы|повторения|повторяющиеся\s+(?:строки|записи)|одинаковые\s+(?:строки|записи))(?:\s+по\s+(?:столбцу\s+)?(.+?))?(?:\s+((?:на|в)\s+лист[а-яё]*\s+.+|в\s+(?:самое\s+)?начало|в\s+(?:самый\s+)?конец|наверх|вниз))?$/i.exec(s);
    if (!m) return null;
    const to = targetOf(m[2] ?? '', ctx);
    if (to === null) return null;
    const params: Record<string, unknown> = { sheet: ctx.sheet };
    if (m[1]) params.key = columnRef(m[1], ctx);
    if (keepM && /^(?:последн|свеж|нов)/i.test(keepM[1])) params.keep = 'last';
    if (to !== undefined) params.to = to;
    if (/^скопируй/i.test(raw)) params.copy = true;
    return [{ op: 'moveDuplicates', params }];
  },
  // Пустые строки: «пустые строки в конец», «перенеси пустые строки на лист Мусор».
  (s, ctx, raw) => {
    const m = /^(?:(?:убери|вынеси|отправь|скопируй|перенеси|собери)(?:те)?\s+)?(?:все\s+)?пустые\s+строки(?:\s+(.+))?$/i.exec(s);
    if (!m) return null;
    const to = targetOf(m[1] ?? '', ctx);
    if (to === null) return null;
    const params: Record<string, unknown> = { sheet: ctx.sheet };
    if (to !== undefined) params.to = to;
    if (/^скопируй/i.test(raw)) params.copy = true;
    return [{ op: 'moveBlankRows', params }];
  },
  // Строки по номерам на другой лист: «строки 5-10 на лист Архив», «скопируй строки 3, 7 на лист Проверка».
  (s, ctx, raw) => {
    const m = /^(?:скопируй(?:те)?\s+|копируй\s+)?(?:строк[аиу]?|ряд[а-яё]*)\s+(.+?)\s+(?:на|в)\s+лист[а-яё]*\s+(.+)$/i.exec(s);
    if (!m) return null;
    const rows = rowSpecs(m[1]);
    const name = unquote(m[2]);
    if (!rows || !name) return null;
    const params: Record<string, unknown> = { sheet: ctx.sheet, rows, to: { sheet: ctx.sheets.find((x) => norm(x) === norm(name)) ?? name } };
    if (/^(?:скопируй|копируй)/i.test(raw)) params.copy = true;
    return [{ op: 'moveRowsToSheet', params }];
  },
  // Куски по N строк: «разбей на листы по 100 строк».
  (s, ctx) => {
    const m = /^(?:разбей|разбить|раздели|разделить|нарежь|нарезать|порежь|распредели)(?:те)?\s+(?:(?:таблицу|строки|данные|лист|всё)\s+)?(?:на\s+(?:листы|части|куски|отдельные\s+листы)\s+)?по\s+(\d+)\s+(?:строк[а-яё]*|записей|штук)(?:\s+с\s+(?:префиксом|началом)\s+(.+))?$/i.exec(s);
    if (!m) return null;
    const params: Record<string, unknown> = { sheet: ctx.sheet, count: +m[1] };
    if (m[2]) params.prefix = unquote(m[2]);
    return [{ op: 'splitByCount', params }];
  },
  // Заполнить пустые значением сверху: «заполни пустые ячейки значением сверху в столбце Клиент».
  (s, ctx) => {
    const v = /^(?:заполни(?:те)?|заполнить|протяни(?:те)?|протянуть|растяни(?:те)?|размножь(?:те)?)\s+(.+)$/i.exec(s);
    if (!v) return null;
    // Слова направления — «сверху», «вниз», «значением выше» — в любом месте фразы.
    const DIR = /(?:(?:значени[ея]м?|данными)\s+)?(?:сверху|вниз|из\s+ячейки\s+выше|предыдущим\s+значением|значени[ея]м?\s+выше)/i;
    if (!DIR.test(v[1])) return null;
    const rest = v[1]
      .replace(DIR, ' ')
      .replace(/(?:^|\s)(?:пустые\s+ячейки|пустые|пропуски|пустоты|значения)(?=\s|$)/gi, ' ')
      .replace(/\s+/g, ' ')
      .trim();
    const params: Record<string, unknown> = { sheet: ctx.sheet };
    if (rest) {
      const c = /^(?:(?:в|по|для)\s+)?(?:столбец|столбц[а-яё]*|колонк[а-яё]*)\s+(.+)$/i.exec(rest);
      if (!c) return null;
      params.columns = splitList(c[1]).map((x) => columnRef(x, ctx));
    }
    return [{ op: 'fillDown', params }];
  },
  // Сортировка: «отсортируй по Дате по убыванию, затем по Сумме».
  (s, ctx) => {
    const SORT = /^(?:отсортируй(?:те)?|отсортировать|сортируй|сортировать|сортировка|упорядочь|упорядочить)/i;
    let m = new RegExp(`${SORT.source}(?:\\s+(?:строки|таблицу|данные|все))?\\s+по\\s+(.+)$`, 'i').exec(s);
    // «отсортируй Сумму по убыванию» — столбец перед направлением.
    const m2 = m ? null : new RegExp(`${SORT.source}\\s+(.+?)\\s+(по\\s+(?:убыванию|возрастанию))$`, 'i').exec(s);
    if (m2) m = [m2[0], `${m2[1]} ${m2[2]}`] as unknown as RegExpExecArray;
    if (!m) return null;
    if (/^алфавиту(?:\s|$)/i.test(m[1])) return null;
    const keys = m[1].split(/\s*,\s*(?:(?:затем|потом|а\s+потом)\s+)?по\s+|\s+(?:затем|потом|а\s+потом|и)\s+по\s+/i).map((k) => {
      // Собственный порядок: «Статусу в порядке: новый, в работе, готов».
      const custom = /^(.+?)\s+(?:в\s+порядке|по\s+списку|списком)\s*:?\s*(.+)$/i.exec(k);
      if (custom) return { column: columnRef(custom[1], ctx), customOrder: splitList(custom[2]).map(unquote) };
      // Направление перед названием: «по убыванию Суммы».
      const pre = /^(убыванию|возрастанию)\s+(.+)$/i.exec(k);
      if (pre) return { column: columnRef(pre[2], ctx), descending: /убыв/i.test(pre[1]) };
      const d = /^(.+?)(?:\s*,?\s+(по\s+убыванию|по\s+возрастанию|убыв[а-яёa-z0-9_]*|возраст[а-яёa-z0-9_]*|от\s+большего\s+к\s+меньшему|от\s+меньшего\s+к\s+большему|от\s+я\s+до\s+а|от\s+а\s+до\s+я|сначала\s+новые|сначала\s+старые|сначала\s+большие|сначала\s+маленькие))?$/i.exec(k)!;
      const desc = !!d[2] && /убыв|от большего|от я|новые|большие/i.test(d[2]);
      return { column: columnRef(d[1], ctx), descending: desc };
    });
    return [{ op: 'sortRows', params: { sheet: ctx.sheet, keys } }];
  },
  // Строки в обратном порядке: «переверни строки», «строки в обратном порядке».
  (s, ctx) => {
    if (
      /^(?:(?:переверни|разверни|расставь|поставь)\s+)?(?:все\s+)?(?:строки|записи|таблицу|данные)\s+в\s+обратном\s+порядке$/i.test(s) ||
      /^(?:переверни|разверни)\s+(?:все\s+)?(?:строки|записи|таблицу|данные)(?:\s+(?:вверх\s+ногами|задом\s+наперёд|задом\s+наперед))?$/i.test(s) ||
      /^обратн[а-яё]+\s+порядок\s+(?:строк|записей)$/i.test(s)
    )
      return [{ op: 'reverseRows', params: { sheet: ctx.sheet } }];
    return null;
  },
  // Порядок столбцов целиком.
  (s, ctx) => {
    if (/^(?:(?:упорядочь|расставь|отсортируй|сортируй|расположи)\s+)?(?:все\s+)?(?:столбцы|колонки)\s+по\s+алфавиту$/i.test(s))
      return [{ op: 'reorderColumns', params: { sheet: ctx.sheet, preset: 'alphabetical' } }];
    if (/^(?:(?:разверни|переверни|поставь|расставь)\s+)?(?:все\s+)?(?:столбцы|колонки)\s+в\s+обратном\s+порядке$|^обратн[а-яёa-z0-9_]+\s+порядок\s+(?:столбцов|колонок)$/i.test(s))
      return [{ op: 'reorderColumns', params: { sheet: ctx.sheet, preset: 'reverse' } }];
    // Явный порядок: «столбцы в порядке: Товар, Цена, Сумма», «порядок столбцов: C, A, B».
    const m = /^(?:(?:расставь|упорядочь|расположи)\s+)?(?:столбцы|колонки)\s+(?:в\s+порядке|так|по\s+порядку)\s*:?\s*(.+)$|^порядок\s+(?:столбцов|колонок)\s*:?\s*(.+)$/i.exec(s);
    if (m) {
      const order = splitList(m[1] ?? m[2]).map((n) => columnRef(n, ctx));
      if (order.length >= 2) return [{ op: 'reorderColumns', params: { sheet: ctx.sheet, order } }];
    }
    return null;
  },
  // Обмен листов: «поменяй местами листы Январь и Февраль».
  (s, ctx) => {
    const m = /^(?:поменяй(?:те)?|поменять|обменяй|обменять)\s+местами\s+листы\s+(.+?)\s+(?:и|с)\s+(.+)$/i.exec(s);
    if (!m) return null;
    const find = (x: string) => ctx.sheets.findIndex((n) => norm(n) === norm(unquote(x)));
    let i = find(m[1]);
    let j = find(m[2]);
    if (i < 0 || j < 0 || i === j) return null;
    if (i > j) [i, j] = [j, i];
    // Правый лист — на место левого, затем левый (сдвинулся на одну позицию) — на место правого.
    return [
      { op: 'moveSheet', params: { sheet: ctx.sheets[j], position: i + 1 } },
      { op: 'moveSheet', params: { sheet: ctx.sheets[i], position: j + 1 } },
    ];
  },
  // Обмен: «поменяй местами столбцы B и E», «строки 3 и 7», «A1:B2 и D1:E2», «поменяй Цену и Сумму местами».
  (s, ctx) => {
    let m = /^(?:поменяй(?:те)?|поменять|обменяй|обменять)\s+местами\s+(?:(столбцы|колонки|строки|диапазоны)\s+)?(.+?)\s+(?:и|с)\s+(.+)$/i.exec(s);
    if (!m) {
      const t = /^(?:поменяй(?:те)?|поменять|обменяй|обменять)\s+(?:(столбцы|колонки|строки|диапазоны)\s+)?(.+?)\s+(?:и|с)\s+(.+?)\s+местами$/i.exec(s);
      if (t) m = t;
    }
    if (!m) return null;
    const [, kind, a, b] = m;
    if (kind?.toLowerCase() === 'строки' || (!kind && /^\d+$/i.test(a) && /^\d+$/i.test(b))) {
      let x = parseInt(a, 10);
      let y = parseInt(b, 10);
      if (!(x > 0 && y > 0) || x === y) return null;
      if (x > y) [x, y] = [y, x];
      // Нижнюю ставим на место верхней, затем верхнюю (теперь x+1) — на прежнее место нижней.
      return [
        { op: 'moveRows', params: { sheet: ctx.sheet, rows: [y], target: { before: x } } },
        { op: 'moveRows', params: { sheet: ctx.sheet, rows: [x + 1], target: { after: y } } },
      ];
    }
    const ra = kind ? null : rangeArg(a, ctx);
    const rb = kind ? null : rangeArg(b, ctx);
    if (ra && rb && /\d/i.test(a) && /\d/i.test(b)) return [{ op: 'swapRanges', params: { a: ra, b: rb } }];
    // Столбцы: порядок «b, a» на местах «a, b» — обмен через reorderColumns.
    return [{ op: 'reorderColumns', params: { sheet: ctx.sheet, order: [columnRef(b, ctx), columnRef(a, ctx)] } }];
  },
  // По условию: «строки где Остаток = 0 на лист Архив», «… в конец».
  (s, ctx) => {
    const m = /^(скопируй(?:те)?\s+|скопировать\s+|копируй\s+|продублируй\s+)?(?:все\s+)?(?:строк[аиу]?|записи)\s*,?\s+(?:где|в\s+которых|у\s+которых|если)\s+(.+?)\s+(на\s+лист|в\s+лист|на\s+новый\s+лист|в\s+(?:самое\s+)?начало|в\s+(?:самый\s+)?конец|наверх|вниз|(?:перед|после)\s+строк[а-яё]+\s+\d+$)\s*(.*)$/i.exec(s);
    if (!m) return null;
    const copy = !!m[1];
    m.splice(1, 1); // дальше — как у переноса: [1] условия, [2] куда, [3] имя листа
    // Смесь «и» с «или» без скобок неоднозначна — такая команда не выполняется, чтобы не увезти лишние строки.
    const where = parseConditions(m[1].replace(/,\s*$/, ''), ctx);
    if (!where) return null;
    const { conds, join } = where;
    const dest = m[2];
    let to: unknown;
    if (/лист/i.test(dest)) {
      const sheet = unquote(m[3]);
      if (!sheet) return null;
      to = { sheet: ctx.sheets.find((x) => norm(x) === norm(sheet)) ?? sheet };
    } else {
      if (m[3]) return null;
      to = /строк/i.test(dest) ? targetOf(dest, ctx) : START.test(dest) ? 'start' : 'end';
    }
    const params: Record<string, unknown> = { sheet: ctx.sheet, conditions: conds, join, to };
    if (copy) params.copy = true;
    return [{ op: 'moveRowsByCondition', params }];
  },
  // Сдвиг строк: «строку 5 вверх на 2», «строки 3-4 ниже на 1», «строку 7 выше».
  (s, ctx) => {
    const m = SHIFT_ROW.exec(s);
    if (!m) return null;
    const specs = rowSpecs(m[1]);
    const dir = m[2] ?? m[5];
    const n = +(m[3] ?? m[4] ?? 0) || (/выше|ниже/i.test(dir) ? 1 : 0);
    if (!specs || specs.length !== 1 || !n) return null; // «вверх/вниз» без числа — «в начало/конец»
    const x = specs[0];
    const [a, b] = typeof x === 'number' ? [x, x] : [Math.min(x.from, x.to), Math.max(x.from, x.to)];
    let target: unknown;
    if (/вверх|выше/i.test(dir)) target = a - n < firstDataRow(ctx) ? 'start' : { before: a - n };
    else target = ctx.rows && b + n >= ctx.rows ? 'end' : { after: b + n };
    return [{ op: 'moveRows', params: { sheet: ctx.sheet, rows: specs, target } }];
  },
  // Строки: «строки 5-10 в конец», «строку 5 перед 2», «строку 7 на место 3».
  (s, ctx) => {
    const m = /^(?:(?:строк[аиу]?|ряд[а-яёa-z0-9_]*)\s+)?(.+?)\s+(в\s+(?:самое\s+)?начало|в\s+(?:самый\s+)?конец|наверх|вниз|в\s+самый\s+(?:верх|низ)|(?:сразу\s+)?перед\s+(?:строкой\s+)?(\d+)|(?:сразу\s+)?после\s+(?:строки\s+)?(\d+)|на\s+место\s+(?:строки\s+)?(\d+))$/i.exec(s);
    if (!m) return null;
    const isRows = /^(?:строк|ряд)/i.test(s);
    const rows = rowSpecs(m[1]);
    if (!rows || (!isRows && !/^\d/i.test(m[1]))) return null;
    let target: unknown;
    if (m[3]) target = { before: +m[3] };
    else if (m[4]) target = { after: +m[4] };
    else if (m[5]) target = +m[5] < firstRow(rows) ? { before: +m[5] } : { after: +m[5] };
    else target = START.test(m[2]) || /верх/i.test(m[2]) ? 'start' : 'end';
    return [{ op: 'moveRows', params: { sheet: ctx.sheet, rows, target } }];
  },
  // Транспонирование: «транспонируй A1:C5 в F1».
  (s, ctx) => {
    const m = /^(?:транспонируй(?:те)?|транспонировать|поверни)\s+(?:диапазон\s+)?(\S+)(?:\s+(?:в|на)\s+(\S+))?$/i.exec(s);
    if (!m) return null;
    const range = rangeArg(m[1], ctx);
    const to = m[2] ? cellArg(m[2]) : undefined;
    if (!range || to === null) return null;
    return [{ op: 'transpose', params: to ? { range, to } : { range } }];
  },
  // Лист: «лист Архив в конец», «лист Итоги первым», «лист 2024 на место 1».
  (s, ctx) => {
    const m = /^лист\s+(.+?)\s+(в\s+начало|в\s+конец|первым|последним|(?:на\s+место|на\s+позицию)\s+(\d+)|(перед|после|за)\s+(?:лист[а-яё]*\s+)?(.+)|([а-яё]+))$/i.exec(s);
    if (!m) return null;
    const name = unquote(m[1]);
    // «перед Итогами» — лист «Итоги»: сначала точное имя, затем по основе слова.
    const idx = (x: string) => {
      const i = ctx.sheets.findIndex((n) => norm(n) === norm(x));
      return i >= 0 ? i : ctx.sheets.findIndex((n) => stemPhrase(n) === stemPhrase(x));
    };
    const sheet = ctx.sheets.find((x) => norm(x) === norm(name)) ?? name;
    let position: number;
    if (m[3]) position = +m[3];
    else if (m[4]) {
      // «перед листом Y» / «после листа Y»: место считается после того, как лист убран со своего.
      const i = idx(name);
      const j = idx(unquote(m[5]));
      if (i < 0 || j < 0 || i === j) return null;
      const before = /перед/i.test(m[4]);
      position = (i < j ? j : j + 1) + (before ? 0 : 1);
    } else if (m[6]) {
      const o = ordinal(m[6]);
      if (!o) return null;
      position = Math.min(o, ctx.sheets.length);
    } else position = /начало|первым/i.test(m[2]) ? 1 : ctx.sheets.length;
    return [{ op: 'moveSheet', params: { sheet, position } }];
  },
  // Диапазон: «B2:D20 в Лист2!F5», «B2:D20 → F5», «скопируй A1:B5 в D1».
  (s, ctx) => {
    const m = /^(скопируй(?:те)?\s+|скопировать\s+|копируй\s+)?(?:диапазон\s+|ячейки\s+|ячейку\s+)?(\S+)\s*(?:\s(?:в|на|к)\s|→|->|=>)\s*(?:ячейку\s+)?(\S+)(?:\s+со\s+сдвигом\s+(вниз|вправо))?$/i.exec(s);
    if (!m || !/\d/i.test(m[2])) return null;
    const from = rangeArg(m[2], ctx);
    const to = cellArg(m[3]);
    if (!from || !to) return null;
    if (m[1]) return m[4] ? null : [{ op: 'copyRange', params: { from, to } }]; // копии со сдвигом в каталоге нет
    const mode = !m[4] ? 'replace' : /вниз/i.test(m[4]) ? 'shiftDown' : 'shiftRight';
    return [{ op: 'moveRange', params: { from, to, mode } }];
  },
  // Столбец на место: «Цену на место 2», «Сумму третьей», «столбец D на 2-е место».
  (s, ctx) => {
    const m = /^(.+?)\s+(?:на\s+(?:место|позицию)\s+(\d+)|на\s+(\d+)(?:-?[а-яё]+)?\s+место|([а-яё]+))$/i.exec(s);
    if (!m) return null;
    const pos = m[2] ? +m[2] : m[3] ? +m[3] : ordinal(m[4]);
    if (!pos) return null;
    const names = splitList(m[1].replace(COLUMN_WORD, ''));
    if (names.length !== 1 || /^\d+$/.test(names[0])) return null;
    const ref = columnRef(names[0], ctx);
    return [{ op: 'moveColumns', params: { sheet: ctx.sheet, columns: [ref], target: columnToPosition(ref, pos, ctx) } }];
  },
  // Сдвиг столбца: «Цену влево на 2», «Сумму правее», «сдвинь Дату на 3 вправо».
  (s, ctx) => {
    const m = SHIFT_COL.exec(s);
    if (!m) return null;
    const names = splitList(m[1].replace(COLUMN_WORD, ''));
    if (names.length !== 1 || /^\d+$/.test(names[0])) return null;
    const ref = columnRef(names[0], ctx);
    const i = colIndex(ref, ctx);
    if (i < 0) return null; // без текущего места сдвиг не посчитать
    const dir = m[2] ?? m[5];
    const n = +(m[3] ?? m[4] ?? 1);
    const pos = /влево|левее/i.test(dir) ? i + 1 - n : i + 1 + n;
    return [{ op: 'moveColumns', params: { sheet: ctx.sheet, columns: [ref], target: columnToPosition(ref, pos, ctx) } }];
  },
  // Столбцы: «столбец C перед A», «Цену после Количества», «Цена, Сумма в конец».
  (s, ctx) => {
    const m = /^(.+?)\s+(в\s+(?:самое\s+)?начало|в\s+(?:самый\s+)?конец|влево\s+до\s+упора|вправо\s+до\s+упора|первым|последним|(?:сразу\s+)?(?:перед|до)\s+(.+)|(?:сразу\s+)?(?:после|за)\s+(.+))$/i.exec(s);
    if (!m) return null;
    const names = splitList(m[1].replace(COLUMN_WORD, ''));
    if (!names.length || names.some((n) => /^\d+$/.test(n))) return null;
    let target: unknown;
    if (m[3]) target = { before: columnRef(m[3], ctx) };
    else if (m[4]) target = { after: columnRef(m[4], ctx) };
    else target = /начало|влево|первым/i.test(m[2]) ? 'start' : 'end';
    return [{ op: 'moveColumns', params: { sheet: ctx.sheet, columns: names.map((n) => columnRef(n, ctx)), target } }];
  },
];

/** Части составной команды: «…, затем …», «…; …», «… и отсортируй …». */
const SPLIT =
  /\s*;\s*|\s*,?\s+(?:затем|потом|после\s+этого|а\s+потом)\s+(?!по\s)|\s*,\s*(?=(?:перенес|перемест|передвин|сдвин|постав|помест|помен|обмен|отсортир|сортир|упорядоч|транспон|скопир|строк|столбц|колонк|лист|перелож|перекин|перетащ|подвин|закин|заполн)\S*\s)|\s+и\s+(?=(?:перенес|перемест|передвин|сдвин|постав|помест|помен|обмен|отсортир|сортир|упорядоч|транспон|скопир|перелож|перекин|перетащ|подвин|закин)\S*\s)/i;

/** Слово «затем» внутри названия в кавычках — часть названия, а не граница команды. */
function splitOutsideQuotes(s: string): string[] {
  const names: string[] = [];
  const masked = s.replace(/«[^»]*»|"[^"]*"/g, (x) => `\u0001${names.push(x) - 1}\u0002`);
  return masked.split(SPLIT).map((p) => p.replace(/\u0001(\d+)\u0002/g, (_, i: string) => names[+i]));
}

/** Вежливые и «разговорные» слова в начале и в конце фразы не меняют смысла: «мне надо, чтобы ты перенёс…» → «перенеси…». */
const FILLER_HEAD =
  /^(?:пожалуйста|пож|плиз|добавь(?=,)|прошу(?:\s+(?:тебя|вас))?|будь(?:те)?\s+добр[а-яё]*|мне\s+(?:нужно|надо|необходимо|хочется)|нужно|надо|необходимо|(?:я\s+)?хочу(?:,?\s+чтобы\s+(?:ты|вы))?|хотел[а-я]*\s+бы|хотелось\s+бы|давай(?:те)?|можешь|можете|ты\s+можешь|вы\s+можете|не\s+мог(?:ли)?\s+бы\s+(?:ты|вы)|смог(?:ли)?\s+бы\s+(?:ты|вы)|сделай(?:те)?|ну|так|слушай(?:те)?|значит|итак|а\s+теперь|теперь|и|а)(?=[\s,:;-]|$)[\s,:;-]*/i;
const FILLER_TAIL = /[\s,;]*(?:пожалуйста|плиз|спасибо|если\s+можно|будь\s+добр|будьте\s+добры)$/i;

export function untangle(text: string): string {
  let s = text;
  for (let i = 0; i < 4; i++) {
    const t = s.replace(FILLER_HEAD, '');
    if (t === s) break;
    s = t;
  }
  return s.replace(FILLER_TAIL, '').trim();
}

/** Столбцы, названные в вызовах, которых в таблице нет: возможно, фраза вовсе не о столбцах. */
function unknownColumns(calls: OpCall[], ctx: ParseContext): string[] {
  const named = (c: OpCall): unknown[] => {
    const p = c.params as Record<string, unknown>;
    const column = (x: unknown) => (x as { column: string }).column;
    switch (c.op) {
      case 'moveColumns':
        return [...(p.columns as string[]), ...(p.target && typeof p.target === 'object' ? Object.values(p.target) : [])];
      case 'reorderColumns':
        return (p.order as string[] | undefined) ?? [];
      case 'sortRows':
        return (p.keys as unknown[]).map(column);
      case 'moveRowsByCondition':
        return (p.conditions as unknown[]).map(column);
      case 'groupRows':
      case 'splitByColumn':
        return [p.column];
      case 'moveValuesBetweenColumns':
        return [p.from, p.to];
      default:
        return [];
    }
  };
  return calls.flatMap(named).filter((n): n is string => typeof n === 'string' && !n.startsWith('#') && !ctx.headers.includes(n));
}

/** Команда понятна, но столбец назван не целиком («Цена» вместо «Цена опт») — пусть программа спросит. */
function asksColumn(calls: OpCall[], ctx: ParseContext): boolean {
  const names = unknownColumns(calls, ctx);
  return names.length > 0 && names.every((n) => partOfHeader(n, ctx.headers));
}

const guessed = (calls: OpCall[], ctx: ParseContext) => unknownColumns(calls.filter((c) => c.op === 'moveColumns'), ctx).length > 0;

/** Оба вида локальных команд используются и сервисом, и при проверке встроенной справки. */
export function parseLocal(text:string,ctx:ParseContext){
  const action=shopAction(text,ctx);
  return action ? {kind:'shop' as const,action} : parseCommand(text,ctx);
}

/**
 * Команда словами. Сначала — как написана; если не понята или в ней названы столбцы, которых нет,
 * пробуются другие прочтения (см. everyday.ts). Выигрывает первое, где всё названное есть в таблице.
 */
export function parseCommand(text: string, ctx: ParseContext): ParseResult {
  const solid = (r: ParseResult) => r.kind !== 'unknown' && !(r.kind === 'calls' && unknownColumns(r.calls, ctx).length);
  const first = parsePhrase(text, ctx);
  if (solid(first) || (first.kind === 'calls' && asksColumn(first.calls, ctx))) return first;
  let doubtful = first;
  const seen = new Set([text]);
  let said = text;
  for (const step of [(s: string) => dropLinks(plainWords(untangle(s))), (s: string) => fixTypos(s, ctx), (s: string) => realHeaders(s, ctx)]) {
    said = step(said);
    for (const phrase of [said, dropSlangVerb(said)]) {
      if (seen.has(phrase)) continue;
      seen.add(phrase);
      const r = parsePhrase(phrase, ctx);
      if (solid(r)) return r;
      if (doubtful.kind === 'unknown') doubtful = r;
    }
  }
  // «найди чай и скопируй на лист Чай»: слово ищется, даже если в таблице его пока нет.
  const find = doubtful.kind === 'unknown' ? FIND_AND_MOVE.exec(plainWords(untangle(text))) : null;
  if (find && /^[а-яёіїєґa-z0-9-]+(?: [а-яёіїєґa-z0-9-]+)?$/i.test(find[1])) {
    const r = parsePhrase(`${/^ско/i.test(find[2]) ? 'скопируй ' : ''}строки со словом ${find[1]} ${find[3]}`, ctx);
    if (solid(r)) return r;
  }
  // Название из одного-двух слов — скорее всего, ошибка в названии: программа предложит похожие столбцы.
  // Длинное «название» — это непонятая часть фразы: честнее сказать «не понял» (или спросить ИИ).
  if (doubtful.kind === 'calls' && unknownColumns(doubtful.calls, ctx).some((n) => (n.split(' ').length > 2 || /^\d+\s|(?:^|\s)(?:строк|столб|колонк|лист)|^(?:скопируй|копируй|продублируй|не|кроме)\s/i.test(n)) && !text.includes(`«${n}»`))) return { kind: 'unknown' };
  return doubtful;
}

/** «найди молоко и перенеси на лист Молочка» — одно действие, а не два. */
const FIND_AND_MOVE = /^(?:найди|отбери|выбери|возьми|отыщи|знайди)(?:те)?\s+(.+?)\s+(?:и|та|і)\s+(перенеси|перемести|отправь|вынеси|положи|закинь|скинь|скопируй|скопіюй)(?:те)?\s+(?:их\s+|его\s+|всё\s+|все\s+)?((?:на|в)\s+.+|наверх|вниз)$/i;

/** «строки со статусом оплачен скопируй на лист Архив»: глагол в середине → в начало. */
const LATE_VERB = /^(?!скопируй|копируй)([^,;]*?\S)\s+(скопируй|копируй|продублируй|перенеси|перемести|отправь|вынеси|переложи)(?:те)?\s+((?:на|в)\s+(?:\S+\s+)?(?:лист|начало|конец).*|наверх|вниз)$/i;

/** «больше трёх», «меньше чем 5», «выше 100», «не менее 10», «хотя бы 5» → «больше 3», «меньше 5», «больше 100», «не меньше 10». */
function comparisons(s: string): string {
  if (/^строк[а-яё]*\s+\d/i.test(s)) return s; // «строку 5 выше 3» — о месте, а не о сравнении
  return s
    .split(/(«[^»]*»|"[^"]*")/)
    .map((p, i) =>
      i % 2
        ? p
        : p
            .replace(/(\s)(больше|меньше|свыше|выше|ниже|более|менее|дороже|дешевле|превышает|хотя\s+бы|как\s+минимум|минимум|максимум|не\s+выше|не\s+ниже)\s+(?:чем\s+)?(\d[\d.,]*|[а-яё']+)(?=[\s,]|$)/gi, (all, sp: string, word: string, num: string) => {
              const n = /^\d/.test(num) ? num : NUMBER_WORDS[norm(num)] ?? NUMBER_WORDS[num.toLowerCase()];
              if (n === undefined) return all;
              const w = norm(word);
              // «всё, что дороже 500»: столбец не назван, слово о цене ещё понадобится.
              if (/^(?:дороже|дешевле)/.test(w)) return `${sp}${word} ${n}`;
              const not = /(?:^|\s)не$/i.test(p.slice(0, p.indexOf(all)));
              const sign = /^(?:хотя|как|минимум|не ниже)/.test(w) ? 'не меньше' : /^(?:максимум|не выше)/.test(w) ? 'не больше' : /^(?:меньше|ниже|менее)/.test(w) ? 'меньше' : 'больше';
              return `${sp}${not ? sign.replace(/^не /, '') : sign} ${n}`;
            }),
    )
    .join('');
}

function parsePhrase(text: string, ctx: ParseContext): ParseResult {
  // Шаблоны не зависят от регистра, а названия (новый лист «Архив», значение условия) сохраняют
  // написание пользователя.
  const s = untangle(text.replace(/\s+/g, ' ').trim().replace(/[.!]+$/, '')).replace(FIND_AND_MOVE, (_, what: string, verb: string, dest: string) => `${/^ско/i.test(verb) ? 'скопируй ' : ''}${what} ${dest}`);
  const recipe = /^(?:выполни(?:ть)?|запусти(?:ть)?|примени(?:ть)?)\s+рецепт\s+(.+)$/i.exec(s);
  if (recipe) return { kind: 'recipe', name: unquote(recipe[1]) };
  const calls: OpCall[] = [];
  const parts = splitOutsideQuotes(s);
  for (let part of parts) {
    const raw = comparisons(untangle(part.trim())).replace(LATE_VERB, '$2 $1 $3'); // с глаголом: «перенеси»/«скопируй» различают перенос и копирование
    // Перенос значений между таблицами и файлами — разбор по смыслу, до жёстких шаблонов.
    const tr = parseTransfer(raw, ctx, (text, headers) => {
      const parsed = parseConditions(text, { ...ctx, headers });
      return parsed && { conditions: parsed.conds, join: parsed.join };
    });
    if (tr) {
      if (tr.from.docId !== tr.to.docId) {
        // Между файлами в одной команде с другими действиями не выполняется: у файлов раздельные истории.
        return parts.length === 1 ? { kind: 'transfer', transfer: tr } : { kind: 'unknown' };
      }
      const p: Record<string, unknown> = { sheet: tr.to.sheet, from: tr.from.sheet };
      if (tr.key) p.key = tr.key;
      if (tr.fromKey) p.fromKey = tr.fromKey;
      if (tr.skipDuplicates) p.skipDuplicates = true;
      if (tr.sourceFilter) p.sourceFilter = tr.sourceFilter;
      if (tr.onlyMissing) p.onlyMissing = true;
      if (tr.keepFormulas) p.keepFormulas = true;
      if (tr.columns) p.columns = tr.columns;
      if (tr.fill !== 'empty') p.fill = tr.fill;
      if (tr.addMissing) p.addMissing = true;
      if (tr.move) p.move = true;
      calls.push({ op: 'transferByKey', params: p });
      continue;
    }
    part = rowWords(selectionWords(raw.replace(VERB, ''), ctx), ctx);
    if (!part) continue;
    const run = (phrase: string): OpCall[] | null => {
      for (const r of [...arrangeRules, ...reshapeRules, ...rules]) {
        const found = r(phrase, ctx, raw);
        if (found) return found;
      }
      return null;
    };
    let done = run(part);
    // Точные шаблоны — первыми. Разговорный оборот пробуем, когда они не подошли или подошли,
    // но «столбца» с таким названием нет: «последние 3 строки в начало» — это не столбец.
    if (!done || (unknownColumns(done, ctx).length && !asksColumn(done, ctx))) {
      const plain = rephrase(part, ctx);
      const again = plain === part ? null : run(plain);
      if (again && !(guessed(again, ctx) && NOT_COLUMN.test(plain))) done = again;
      // Условие или сортировка по столбцу, которого нет, остаются: программа спросит, какой столбец имелся в виду.
      else if (done && guessed(done, ctx) && NOT_COLUMN.test(part)) done = null;
    }
    if (!done) return { kind: 'unknown' };
    calls.push(...done);
  }
  return calls.length ? { kind: 'calls', calls } : { kind: 'unknown' };
}

/** Ближайший пример встроенной команды — по общим словам (с учётом окончаний). */
export function closestExample(text: string, examples: string[]): string {
  const words = new Set(norm(text).split(/[^а-яa-z0-9]+/i).filter(Boolean).map(stem));
  let best = examples[0];
  let score = -1;
  for (const ex of examples) {
    const w = norm(ex).split(/[^а-яa-z0-9]+/i).filter(Boolean).map(stem);
    const hit = w.filter((x) => words.has(x)).length / Math.sqrt(w.length || 1);
    if (hit > score) {
      score = hit;
      best = ex;
    }
  }
  return best;
}

const COLUMN_KEYS = new Set(['columns', 'column', 'before', 'after', 'order', 'key', 'fromKey', 'otherKey', 'likeKey', 'uniqueBy', 'rows', 'values', 'sum', 'alternateBy', 'under', 'a', 'b', 'keep']);

/**
 * Ответ на уточняющий вопрос: название столбца name в вызовах заменяется строгой буквой «#D».
 * Меняются только поля, где указывается столбец (значения условий не трогаются).
 */
export function replaceColumn(calls: OpCall[], name: string, letters: string): OpCall[] {
  const n = norm(name);
  const walk = (v: unknown, colField: boolean, fromTo = false): unknown => {
    if (typeof v === 'string') return colField && norm(v) === n ? `#${letters}` : v;
    if (Array.isArray(v)) return v.map((x) => walk(x, colField));
    if (v && typeof v === 'object') return Object.fromEntries(Object.entries(v).map(([k, x]) => [k, walk(x, COLUMN_KEYS.has(k) || (fromTo && (k === 'from' || k === 'to')) || (colField && k !== 'value'))]));
    return v;
  };
  // «from»/«to» — столбцы только у «из столбца в столбец»; у переноса по ключу «from» — лист.
  return calls.map((c) => ({ op: c.op, params: walk(c.params, false, c.op === 'moveValuesBetweenColumns') }));
}
