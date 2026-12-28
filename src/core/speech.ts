// i18n-ok-file: разговорные обороты русского языка — часть грамматики команд, а не текст интерфейса.
//
// «Своими словами» без ИИ: разговорная фраза → та же мысль словами, которые знают правила commands.ts.
// Здесь только замена текста на текст. Поэтому новый оборот не может обойти проверки операций,
// а если оборот не подошёл, фраза остаётся как была.
import { colToLetters } from './address';
import type { ParseContext } from './commands';
import { conceptHeader, headerByConcept } from './everyday';
import { looseKey, norm, splitList, stemPhrase, unquote } from './words';

const COLUMN_WORD = /^(?:столбец|столбц[а-яё]*|колонк[а-яё]*|пол[еяю]м?)\s+/i;

/** Заголовок, который назвал пользователь (падеж не важен); null — такого столбца нет или их несколько. */
export function headerOf(text: string, ctx: ParseContext): string | null {
  const name = unquote(text.trim().replace(COLUMN_WORD, ''));
  if (!name) return null;
  const n = norm(name);
  const exact = ctx.headers.find((h) => h && norm(h) === n);
  if (exact) return exact;
  const st = stemPhrase(name);
  const byStem = ctx.headers.filter((h) => h && stemPhrase(h) === st);
  if (byStem.length) return byStem.length === 1 ? byStem[0] : null;
  const loose = ctx.headers.filter((h) => h && looseKey(h) === looseKey(name));
  if (loose.length) return loose.length === 1 ? loose[0] : null;
  return headerByConcept(name, ctx.headers);
}

const quote = (h: string) => `«${h}»`;

const NUMBERS: Record<string, number> = { один: 1, одну: 1, одна: 1, два: 2, две: 2, три: 3, четыре: 4, пять: 5, шесть: 6, семь: 7, восемь: 8, девять: 9, десять: 10, двадцать: 20, пятьдесят: 50, сто: 100 };
const ORDINALS = ['перв', 'втор', 'трет', 'четв', 'пят', 'шест', 'седьм', 'восьм', 'девят', 'десят'];

/** «второй» → 2, «последний» → число столбцов. */
function ordinalColumn(word: string, ctx: ParseContext): number | null {
  const w = norm(word);
  const count = Math.max(ctx.headers.length, ctx.cols ?? 0);
  if (/^(?:последн|крайн)/.test(w)) return count || null;
  if (/^предпоследн/.test(w)) return count > 1 ? count - 1 : null;
  const i = ORDINALS.findIndex((o) => w.startsWith(o));
  return i >= 0 ? i + 1 : null;
}

const DEST = '(?:(?:после|перед)\\s+строк[а-яё]+\\s+\\d+|на\\s+(?:новый\\s+|отдельный\\s+)?лист\\s+.+|в\\s+лист\\s+.+|в\\s+(?:самое\\s+)?начало|в\\s+(?:самый\\s+)?конец|наверх|вниз)';
const ROWS = '(?:строк[аиу]?|записи|товары|позиции|заказы|клиентов|товар|все)';

/** «дорогие», «новые» → какой столбец и в каком порядке. */
const PRICE = /^(?:цена|ціна|стоимость|price)$/i;
const DATE = /^(?:дата|date)$/i;
const ADJECTIVES: [RegExp, RegExp, boolean][] = [
  [/^(?:дорог|дорож)/i, PRICE, true],
  [/^(?:дешев|дешёв)/i, PRICE, false],
  [/^(?:нов|свеж|последн)/i, DATE, true],
  [/^стар/i, DATE, false],
];

function sortByAdjective(word: string, ctx: ParseContext): string | null {
  for (const [re, column, desc] of ADJECTIVES) {
    if (!re.test(word)) continue;
    const hits = ctx.headers.filter((h) => column.test(h.trim()));
    if (hits.length === 1) return `отсортируй по ${quote(hits[0])} по ${desc ? 'убыванию' : 'возрастанию'}`;
  }
  return null;
}

/** «Остаток меньше 5», «цена от 10 до 50», «дата раньше 01.05.2026» → условие с понятным знаком. */
function condText(s: string): string {
  return s
    .replace(/,\s*$/, '')
    .replace(/^(.+?)\s+(?:от|между)\s+(\S+)\s+(?:до|и)\s+(\S+)$/i, '$1 >= $2 и $1 <= $3')
    .replace(/\s+(?:раньше|старше|старее|дешевле|до)\s+(?=\d)/i, ' < ')
    .replace(/\s+(?:позже|новее|дороже|после)\s+(?=\d)/i, ' > ')
    .replace(/\s+(?:от|с)\s+(?=\d\S*$)/i, ' >= ');
}

/** «остатком меньше 5» → [«Остаток», «меньше 5»]: самый длинный заголовок в начале фразы. */
function leadingHeader(text: string, ctx: ParseContext): [string, string] | null {
  const words = text.trim().split(/\s+/);
  for (let n = Math.min(words.length, 6); n > 0; n--) {
    const h = headerOf(words.slice(0, n).join(' '), ctx);
    if (h) return [h, words.slice(n).join(' ')];
  }
  return null;
}

const OPERATOR = /^(?:[=<>≥≤≠!]|равн|равен|больше|меньше|свыше|не\s|содерж|начина|заканчива|оканчива|пуст|от\s+\S+\s+до\s|от\s+\d|до\s+\d|раньше|позже|новее|старше|старее|дороже|дешевле|между|в\s+списке)/i;

type Rephrase = (s: string, ctx: ParseContext) => string | null;

const BIG = /^(?:больш|крупн|высок|максимальн|наибольш)/i;
const SMALL = /^(?:маленьк|мал|низк|минимальн|наименьш|небольш)/i;
const COPY = '(скопируй(?:те)?\\s+)?';

/** «оплаченные заказы» → «Оплаченные заказы»: имя нового листа, если пользователь его не назвал. */
function newSheetName(subject: string, ctx: ParseContext): string {
  let text = subject
    .replace(/^(?:скопируй|перенеси|все|всё)(?:те)?\s+/gi, '')
    .replace(/^(?:строк[аиу]?|записи|столбцы|столбец|колонки|колонку)\s*,?\s*(?:где\s+|в\s+которых\s+)?/i, '')
    .replace(/[«»"[\]:*?/\\]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  const cols = splitList(text).map((x) => headerOf(x, ctx));
  if (cols.length && cols.every(Boolean)) text = cols.join(', ');
  const base = (text.charAt(0).toUpperCase() + text.slice(1)).slice(0, 27).trim() || 'Новый лист';
  let name = base;
  for (let i = 2; ctx.sheets.some((x) => norm(x) === norm(name)); i++) name = `${base} ${i}`;
  return name;
}

const rules: Rephrase[] = [
  // «… на отдельный лист» без имени: на «другой» лист — если он один, иначе лист называется по смыслу фразы.
  (s, ctx) => {
    const m = /^(.+?)\s+(?:на|в)\s+(?:(отдельн|нов|друг|соседн|второ)[а-яё]*)\s+лист$/i.exec(s);
    if (!m) return null;
    if (/^кажд/i.test(m[1])) return null; // «каждый статус на отдельный лист» — раскладка по листам
    const others = ctx.sheets.filter((x) => norm(x) !== norm(ctx.sheet));
    if (/^(?:друг|соседн|второ)/i.test(m[2])) return others.length === 1 ? `${m[1]} на лист ${quote(others[0])}` : null;
    return `${m[1]} на лист ${quote(newSheetName(m[1], ctx))}`;
  },
  // «наверх все, где цена больше 100»: место названо раньше самих строк.
  (s) => {
    const m = /^(наверх|вниз|в\s+начало|в\s+конец|(?:на|в)\s+лист\s+(?:«[^»]+»|"[^"]+"|[^\s,]+))\s*,?\s+(\S.{2,})$/i.exec(s);
    return m && !new RegExp(`\\s${DEST}$`, 'i').test(s) ? `${m[2]} ${m[1]}` : null;
  },
  // «последнюю строку сделай первой», «цену первой», «итоги последними».
  (s) => {
    const m = /^(.+?)\s+(перв(?:ой|ым|ыми|ою)|последн(?:ей|им|ими))$/i.exec(s);
    return m && /^строк/i.test(m[1]) ? `${m[1]} ${/^перв/i.test(m[2]) ? 'в начало' : 'в конец'}` : null;
  },
  // «первые 2 столбца в конец», «последние 3 столбца в начало».
  (s, ctx) => {
    const m = /^(перв|последн)[а-яё]*\s+(\d+|[а-яё]+)\s+(?:столбц|столбец|колон)[а-яё]*\s+(.+)$/i.exec(s);
    const n = m && (/^\d+$/.test(m[2]) ? +m[2] : NUMBERS[norm(m[2])]);
    const total = Math.max(ctx.headers.length, ctx.cols ?? 0);
    if (!m || !n || n >= total) return null;
    const from = /^перв/i.test(m[1]) ? 0 : total - n;
    return `столбцы ${Array.from({ length: n }, (_, i) => colToLetters(from + i)).join(', ')} ${m[3]}`;
  },
  // «всё, что дороже 500, на лист Дорогие», «товары новее 01.05.2026 в начало».
  (s, ctx) => {
    const m = new RegExp(`^${COPY}(?:(?:все|всё|${ROWS})\\s*,?\\s+)*(?:(?:что|которые|где|кто)\\s+)?(дороже|дешевле|новее|позже|старше|старее|раньше)\\s+(?:чем\\s+)?(\\d[\\d.,]*)(?:\\s*(?:руб|грн|₽|₴|р)[а-яё.]*)?\\s*,?\\s+(${DEST})$`, 'i').exec(s);
    if (!m) return null;
    const h = conceptHeader(/^(?:дорож|дешев)/i.test(m[2]) ? 'price' : 'date', ctx.headers);
    return h ? `${m[1] ?? ''}строки где ${quote(h)} ${/^(?:дорож|новее|позже)/i.test(m[2]) ? '>' : '<'} ${m[3].replace(/[.,]$/, '')} ${m[4]}` : null;
  },
  // «товары дороже 100, но дешевле 500, на лист Средние».
  (s, ctx) => {
    const m = new RegExp(`^${COPY}(?:(?:все|всё|${ROWS})\\s*,?\\s+)*(?:(?:что|которые|где)\\s+)?(дороже|дешевле)\\s+(\\d[\\d.]*)\\s*,?\\s+(?:(?:но|и|а)\\s+)?(дороже|дешевле)\\s+(\\d[\\d.]*)\\s*,?\\s+(${DEST})$`, 'i').exec(s);
    const h = m && conceptHeader('price', ctx.headers);
    if (!m || !h || m[2].toLowerCase() === m[4].toLowerCase()) return null;
    const sign = (w: string) => (/^дорож/i.test(w) ? '>' : '<');
    return `${m[1] ?? ''}строки где ${quote(h)} ${sign(m[2])} ${m[3]} и ${quote(h)} ${sign(m[4])} ${m[5]} ${m[6]}`;
  },
  // «не оплаченные на лист Долги», «все кроме оплаченных в конец»: значение ищется в самой таблице.
  (s, ctx) => {
    const m = new RegExp(`^${COPY}(?:(?:все|всё|${ROWS})\\s*,?\\s+)*(?:кроме\\s+|не\\s*)(\\S+(?:\\s+\\S+)?)\\s*,?\\s+(${DEST})$`, 'i').exec(s);
    const word = m && m[2].replace(new RegExp(`\\s+(?:строк[а-яё]*|запис[а-яё]*|товар[а-яё]*|позици[а-яё]*|заказ[а-яё]*)$`, 'i'), '');
    const hit = word && !headerOf(word, ctx) ? ctx.findValue?.(unquote(word)) : null;
    return m && hit ? `${m[1] ?? ''}строки где ${quote(hit.column)} не равно ${quote(hit.value)} ${m[3]}` : null;
  },
  // «цена остаток дата в начало»: столбцы через пробел, все слова — заголовки.
  (s, ctx) => {
    const m = /^(?:столбцы\s+)?([^,«»"]+?)\s+(в\s+начало|в\s+конец|(?:после|перед)\s+\S+|на\s+лист\s+.+)$/i.exec(s);
    const words = m ? m[1].split(' ') : [];
    if (words.length < 2 || words.includes('и') || /^(?:строк|товары|заказы|записи|все|всё)/i.test(words[0])) return null;
    const cols = words.map((w) => headerOf(w, ctx));
    return m && cols.every(Boolean) && new Set(cols).size === cols.length ? `столбцы ${cols.map((c) => quote(c!)).join(', ')} ${m[2]}` : null;
  },
  // «отсортируй по цене и остатку», «отсортируй по цене, внутри по остатку».
  (s, ctx) => {
    const m = /^(?:отсортируй|сортируй|упорядочь)(?:те)?\s+по\s+(.+?)(\s+по\s+(?:убыванию|возрастанию))?(?:\s*,\s*(?:а\s+)?внутри(?:\s+\S+)?\s+по\s+|\s+и\s+(?:по\s+)?)(.+?)(\s+по\s+(?:убыванию|возрастанию))?$/i.exec(s);
    const [a, b] = m ? [headerOf(m[1], ctx), headerOf(m[3], ctx)] : [];
    return m && a && b && a !== b ? `отсортируй по ${quote(a)}${m[2] ?? ''}, затем по ${quote(b)}${m[4] ?? ''}` : null;
  },
  // «закончившиеся товары на лист Заказать», «товары, которых нет в наличии, в конец», «то, что есть в наличии, наверх».
  (s, ctx) => {
    const h = conceptHeader('stock', ctx.headers);
    if (!h) return null;
    const noun = `(?:(?:все|всё|то|${ROWS})\\s*,?\\s+)*(?:(?:что|которые|где)\\s+)?`;
    const out = new RegExp(`^${COPY}${noun}(?:закончи[а-яё]+|кончи[а-яё]+|распродан[а-яё]*|проданн[а-яё]+|отсутствующ[а-яё]+|(?:которых\\s+)?нет(?:\\s+в\\s+наличии|\\s+на\\s+складе)?|не\\s+в\\s+наличии|без\\s+остатк[а-яё]+)(?:\\s+${ROWS})?\\s*,?\\s+(${DEST})$`, 'i').exec(s);
    if (out) return `${out[1] ?? ''}строки где ${quote(h)} = 0 или ${quote(h)} пусто ${out[2]}`;
    const zero = new RegExp(`^${COPY}${noun}(нулев|отрицательн)[а-яё]*(?:\\s+${ROWS})?\\s+(${DEST})$`, 'i').exec(s);
    if (zero) return `${zero[1] ?? ''}строки где ${quote(h)} ${/^нул/i.test(zero[2]) ? '= 0' : '< 0'} ${zero[3]}`;
    const has = new RegExp(`^${COPY}${noun}(?:есть\\s+)?в\\s+наличии(?:\\s+${ROWS})?\\s*,?\\s+(${DEST})$`, 'i').exec(s);
    return has ? `${has[1] ?? ''}строки где ${quote(h)} > 0 ${has[2]}` : null;
  },
  // «товары на букву А на лист А», «клиентов на букву М в начало».
  (s, ctx) => {
    const m = new RegExp(`^${COPY}(?:все\\s+)?(\\S+)\\s+на\\s+(?:букву|букв[а-яё]*)\\s+(\\S{1,3})\\s+(${DEST})$`, 'i').exec(s);
    if (!m) return null;
    const h = headerOf(m[2], ctx) ?? conceptHeader('product', ctx.headers);
    return h ? `${m[1] ?? ''}строки где ${quote(h)} начинается с ${m[3]} ${m[4]}` : null;
  },
  // «первые 5 строк в конец», «последние три строки на лист Архив».
  (s, ctx) => {
    const m = /^(скопируй(?:те)?\s+|копируй\s+)?(перв|верхн|последн|нижн)[а-яё]*\s+(\d+|[а-яё]+)\s+(?:строк[а-яё]*|запис[а-яё]*|ряд[а-яё]*|товар[а-яё]*|позици[а-яё]*|заказ[а-яё]*)\s+(.+)$/i.exec(s);
    if (!m) return null;
    const n = /^\d+$/.test(m[3]) ? +m[3] : NUMBERS[norm(m[3])];
    if (!n) return null;
    const first = ctx.headers.length ? 2 : 1;
    if (/^(?:перв|верхн)/i.test(m[2])) return `${m[1] ?? ''}строки ${first}-${first + n - 1} ${m[4]}`;
    if (!ctx.rows) return null;
    return `${m[1] ?? ''}строки ${Math.max(first, ctx.rows - n + 1)}-${ctx.rows} ${m[4]}`;
  },
  // «подними строку 5», «опусти строки 3-4 на 2».
  (s) => {
    const m = /^(подними|поднять|опусти|опустить)(?:те)?\s+(строк[а-яё]*\s+[\d\s,и–—-]+?)(?:\s+на\s+(\d+)(?:\s+[а-яё]+)?|\s+(наверх|вверх|вниз|в\s+начало|в\s+конец|в\s+самый\s+(?:верх|низ)))?$/i.exec(s);
    if (!m) return null;
    const up = /^подн/i.test(m[1]);
    if (m[4]) return `${m[2]} ${up ? 'в начало' : 'в конец'}`;
    return `${m[2]} ${up ? 'вверх' : 'вниз'} на ${m[3] ?? 1}`;
  },
  // Места: «в хвост», «вперёд», «на первое место», «на последнее место».
  (s) => {
    const t = s
      .replace(/\s+(?:в\s+(?:самый\s+)?хвост|на\s+(?:самое\s+)?последнее\s+место|в\s+самую\s+последнюю\s+очередь|крайн[а-яё]+\s+справа)$/i, ' в конец')
      .replace(/\s+(?:впер[её]д|в\s+голову|на\s+(?:самое\s+)?первое\s+место|крайн[а-яё]+\s+слева|в\s+первую\s+очередь)$/i, ' в начало')
      .replace(/^(строк[а-яё]*\s.+?)\s+на\s+(\d+)(?:-?[а-яё]{1,2})?\s+место$/i, '$1 на место $2')
      .replace(/\s+на\s+([а-яё]+)\s+место$/i, (all, w: string) => {
        const i = ORDINALS.findIndex((o) => norm(w).startsWith(o));
        return i >= 0 ? ` на место ${i + 1}` : all;
      });
    return t === s ? null : t;
  },
  // «все столбцы кроме Цены в начало» — то же, что «Цену в конец».
  (s) => {
    const m = /^все\s+(?:столбцы|колонки),?\s+кроме\s+(.+?),?\s+(в\s+начало|в\s+конец)$/i.exec(s);
    return m ? `столбцы ${m[1]} ${/начало/i.test(m[2]) ? 'в конец' : 'в начало'}` : null;
  },
  // «второй столбец в конец», «последний столбец перед Ценой», «столбцы 2 и 3 в начало».
  (s, ctx) => {
    const word = /^([а-яё]+)\s+(?:столбец|колонк[а-яё]*)\s+(.+)$/i.exec(s);
    if (word) {
      const n = ordinalColumn(word[1], ctx);
      return n ? `столбец ${colToLetters(n - 1)} ${word[2]}` : null;
    }
    const nums = /^(?:столбец|столбц[а-яё]*|колонк[а-яё]*)\s+(\d+(?:\s*(?:,|и)\s*\d+)*)\s+(.+)$/i.exec(s);
    if (!nums) return null;
    const list = nums[1].split(/\s*(?:,|и)\s*/);
    // Столбец может и правда называться «2024» — тогда это название, а не номер.
    if (list.some((x) => +x < 1 || +x > 16_384 || ctx.headers.some((h) => norm(h) === x))) return null;
    return `столбцы ${list.map((x) => colToLetters(+x - 1)).join(', ')} ${nums[2]}`;
  },
  // «цену рядом с количеством», «цену к количеству», «цену между товаром и количеством».
  (s, ctx) => {
    const between = /^(.+?)\s+между\s+(.+?)\s+и\s+(.+)$/i.exec(s);
    if (between) {
      const [x, a, b] = [headerOf(between[1], ctx), headerOf(between[2], ctx), headerOf(between[3], ctx)];
      if (!x || !a || !b) return null;
      return `${quote(x)} после ${quote(ctx.headers.indexOf(a) < ctx.headers.indexOf(b) ? a : b)}`;
    }
    const near = /^(.+?)\s+(?:рядом\s+с|возле|около|вплотную\s+к|ближе\s+к|к)\s+(.+)$/i.exec(s);
    if (!near) return null;
    const cols = splitList(near[1].replace(COLUMN_WORD, '')).map((c) => headerOf(c, ctx));
    const to = headerOf(near[2], ctx);
    return to && cols.length && cols.every((c) => c && c !== to) ? `${cols.map((c) => quote(c!)).join(', ')} после ${quote(to)}` : null;
  },
  // «поменяй местами первый и последний столбец».
  (s, ctx) => {
    const m = /^(?:(?:поменяй|обменяй)(?:те)?\s+)?(местами\s+)?([а-яё]+)\s+(?:и|с)\s+([а-яё]+)\s+(?:столбец|столбц[а-яё]*|колонк[а-яё]*)(\s+местами)?$/i.exec(s);
    if (!m || (!m[1] && !m[4])) return null;
    const [a, b] = [ordinalColumn(m[2], ctx), ordinalColumn(m[3], ctx)];
    return a && b && a !== b ? `поменяй местами столбцы ${colToLetters(a - 1)} и ${colToLetters(b - 1)}` : null;
  },
  // «поменяй цену с суммой», «цену и сумму местами», «поменяй строки 3 и 7».
  (s, ctx) => {
    const rows = /^(?:поменяй|обменяй)(?:те)?\s+строки\s+(\d+)\s+(?:и|с)\s+(\d+)$/i.exec(s);
    if (rows) return `поменяй местами строки ${rows[1]} и ${rows[2]}`;
    const m = /^(?:(?:поменяй|обменяй)(?:те)?\s+)?(?:столбцы\s+)?(.+?)\s+(?:и|с)\s+(.+?)(\s+(?:(?:поменяй|обменяй)(?:те)?\s+)?местами|\s+(?:поменяй|обменяй)(?:те)?)?$/i.exec(s);
    if (!m || (!m[3] && !/^(?:поменяй|обменяй)/i.test(s))) return null;
    const [a, b] = [headerOf(m[1], ctx), headerOf(m[2], ctx)];
    return a && b && a !== b ? `поменяй местами столбцы ${quote(a)} и ${quote(b)}` : null;
  },
  // Сортировка: «отсортируй цену», «по цене по убыванию», «товар по алфавиту», «сначала дорогие».
  (s, ctx) => {
    const bare = /^(?:отсортируй|сортируй|упорядочь|расставь)(?:те)?\s+(?!по\s)(.+?)$/i.exec(s);
    const only = bare && headerOf(bare[1], ctx);
    if (only) return `отсортируй по ${quote(only)}`;
    const abc = /^(?:(?:отсортируй|сортируй|упорядочь|расставь)(?:те)?\s+)?(?:по\s+алфавиту\s+по\s+(.+)|(.+?)\s+по\s+алфавиту)$/i.exec(s);
    const byAbc = abc && headerOf(abc[1] ?? abc[2], ctx);
    if (byAbc) return `отсортируй по ${quote(byAbc)}`;
    const by = /^по\s+(.+?)(\s+(?:по\s+(?:убыванию|возрастанию)|от\s+.+\s+(?:к|до)\s+.+))?$/i.exec(s);
    const words = /^по\s+(.+?)\s+(убывание|возрастание|вниз|вверх)$/i.exec(s);
    const wordCol = words && headerOf(words[1], ctx);
    if (wordCol) return `отсортируй по ${quote(wordCol)} по ${/^(?:убыв|вниз)/i.test(words[2]) ? 'убыванию' : 'возрастанию'}`;
    const byCol = by && headerOf(by[1], ctx);
    if (byCol) return `отсортируй по ${quote(byCol)}${by[2] ?? ''}`;
    const adj =
      /^сначала\s+(?:самые\s+)?([а-яё]+)(?:\s+(?:строки|товары|заказы|записи|позиции))?$/i.exec(s) ??
      /^(?:самые\s+)?([а-яё]+)(?:\s+(?:строки|товары|заказы|записи|позиции))?\s+(?:наверх|сначала|в\s+начало|сверху|первыми|впереди)$/i.exec(s);
    if (adj && sortByAdjective(adj[1], ctx)) return sortByAdjective(adj[1], ctx);
    // «большие остатки наверх», «маленькие суммы вниз», «сначала большие остатки».
    const size = /^(сначала\s+)?(?:самые\s+)?([а-яё]+)\s+(.+?)(?:\s+(наверх|в\s+начало|сверху|вниз|в\s+конец|снизу))?$/i.exec(s);
    if (!size || (!size[1] && !size[4]) || !(BIG.test(size[2]) || SMALL.test(size[2]))) return null;
    const h = headerOf(size[3], ctx);
    const down = /^(?:вниз|в\s+конец|снизу)/i.test(size[4] ?? '');
    return h ? `отсортируй по ${quote(h)} по ${BIG.test(size[2]) !== down ? 'убыванию' : 'возрастанию'}` : null;
  },
  // «отсортируй по цене от дорогих к дешёвым», «по дате от новых к старым», «от дешёвых к дорогим».
  (s, ctx) => {
    const m = /^(?:(?:отсортируй|сортируй|упорядочь|расставь)(?:те)?\s+)?(?:(?:строки|товары|таблицу|всё|все)\s+)?(?:(?:по\s+)?(.+?)\s+)?от\s+(?:сам[а-яё]+\s+)?([а-яё]+)\s+(?:к|до)\s+(?:сам[а-яё]+\s+)?([а-яё]+)$/i.exec(s);
    if (!m) return null;
    const desc = /^(?:дорог|нов|свеж|больш|крупн|высок|максим|поздн|последн|я$)/i.test(m[2]);
    const asc = /^(?:деш[её]в|стар|маленьк|меньш|мал|низк|миним|ранн|перв|а$)/i.test(m[2]);
    const h = m[1] ? headerOf(m[1], ctx) : /^(?:дорог|деш[её]в)/i.test(m[2]) ? conceptHeader('price', ctx.headers) : /^(?:нов|стар|свеж)/i.test(m[2]) ? conceptHeader('date', ctx.headers) : null;
    return h && desc !== asc ? `отсортируй по ${quote(h)} по ${desc ? 'убыванию' : 'возрастанию'}` : null;
  },
  // «по алфавиту», «товары по алфавиту», «отсортируй по алфавиту».
  (s, ctx) => {
    if (!/^(?:(?:отсортируй|сортируй|упорядочь|расставь|расположи)(?:те)?\s+)?(?:(?:все\s+)?(?:строки|товары|таблицу|всё|все)\s+)?по\s+(?:алфавиту|названию|именам)$/i.test(s)) return null;
    const h = conceptHeader('product', ctx.headers);
    return h ? `отсортируй по ${quote(h)}` : null;
  },
  // «нулевые остатки на лист Архив», «все строки с нулевым остатком в конец», «отрицательный остаток вниз».
  (s, ctx) => {
    const m = new RegExp(`^(скопируй(?:те)?\\s+)?(?:${ROWS}\\s+)*(?:с\\s+|со\\s+)?(нулев|отрицательн|пуст)[а-яё]*\\s+(.+?)\\s+(${DEST})$`, 'i').exec(s);
    if (!m) return null;
    const h = headerOf(m[3], ctx);
    if (!h) return null;
    const cond = /^нул/i.test(m[2]) ? '= 0' : /^отр/i.test(m[2]) ? '< 0' : 'пусто';
    return `${m[1] ?? ''}строки где ${quote(h)} ${cond} ${m[4]}`;
  },
  // «где пусто в цене в конец», «где не указана цена на лист Проверить».
  (s, ctx) => {
    const m = new RegExp(`^${COPY}(?:все\\s+)?(?:${ROWS}\\s*,?\\s+)?где\\s+(?:(?:пусто|ничего\\s+нет|нет\\s+ничего)\\s+(?:в|во)|не\\s+(?:указан|заполнен|проставлен|задан|введ[её]н)[а-яё]*|нет)\\s+(.+?)\\s+(${DEST})$`, 'i').exec(s);
    const h = m && headerOf(m[2], ctx);
    return m && h ? `${m[1] ?? ''}строки где ${quote(h)} пусто ${m[3]}` : null;
  },
  // «строки без комментария в конец».
  (s, ctx) => {
    const m = new RegExp(`^(скопируй(?:те)?\\s+)?(?:все\\s+)?(?:${ROWS}\\s+)?без\\s+(.+?)\\s+(${DEST})$`, 'i').exec(s);
    const h = m && headerOf(m[2], ctx);
    return m && h ? `${m[1] ?? ''}строки где ${quote(h)} пусто ${m[3]}` : null;
  },
  // «строки со статусом оплачен на лист Архив», «товары с остатком меньше 5 в конец»,
  // «товары где остаток меньше 5 …», «остаток меньше 5 на лист Архив».
  (s, ctx) => {
    const m = new RegExp(`^(скопируй(?:те)?\\s+)?(?:(?:все|всё)\\s+(?=${ROWS}\\s))?(?:(${ROWS}|всё)\\s*,?\\s+(с|со|где|у\\s+которых|в\\s+которых|если)\\s+)?(.+?)\\s*,?\\s+(${DEST})$`, 'i').exec(s);
    if (!m) return null;
    const head = leadingHeader(m[4], ctx);
    if (!head || !head[1]) return null;
    const [h, rest] = head;
    // «товары дороже 100»: сравнивается цена, а не столбец «Товар».
    if (/^(?:дорож|дешевл)/i.test(rest) && h !== conceptHeader('price', ctx.headers)) return null;
    if (/^(?:новее|старше|старее|раньше|позже)/i.test(rest) && h !== conceptHeader('date', ctx.headers)) return null;
    const isOp = OPERATOR.test(rest);
    // «со статусом оплачен или отменён»: значения одного столбца через «или».
    const values = isOp ? [] : rest.split(/\s+или\s+|\s*,\s*/i).map((x) => unquote(x));
    // Без слов «строки с…» нужен явный знак: «Цена Сумма в конец» — это про столбцы.
    // «где товар молоко»: знака нет, но такое значение в этом столбце действительно есть.
    const known = !!m[3] && values.length > 0 && values.every((v) => ctx.findValue?.(v)?.column === h);
    if (!isOp && !known && !(m[3] && /^со?$/i.test(m[3]))) return null;
    // «со статусом оплаченные» → как значение написано в таблице: «Оплачен».
    values.forEach((v, i) => {
      const hit = ctx.findValue?.(v);
      if (hit?.column === h) values[i] = hit.value;
    });
    if (values.length > 1) return `${m[1] ?? ''}строки где ${values.map((v) => `${quote(h)} = ${quote(v)}`).join(' или ')} ${m[5]}`;
    // Несколько условий через «и/или» разбирает основное правило — здесь только подставляем название.
    const cond = isOp ? condText(`${quote(h)} ${rest}`) : `${quote(h)} = ${values[0]?.includes(' ') ? quote(values[0]) : values[0]}`;
    return `${m[1] ?? ''}строки где ${cond} ${m[5]}`;
  },
  // «разбей по статусу на листы», «каждый статус на отдельный лист», «разбей по клиентам».
  (s, ctx) => {
    const m =
      /^(?:разбей|раздели|разложи|раскидай|распредели)(?:те)?\s+(?:(?:строки|таблицу|данные|товары|заказы|всё|все)\s+)?по\s+(?:столбцу\s+)?(.+?)(?:\s+на\s+(?:отдельные\s+|разные\s+)?листы|\s+по\s+(?:отдельным\s+|разным\s+)?листам)?$/i.exec(s) ??
      /^кажд[а-яё]+\s+(.+?)\s+на\s+(?:свой|отдельный|свою|отдельную)\s+(?:лист|вкладку)$/i.exec(s);
    const h = m && headerOf(m[1], ctx);
    return h ? `разложи строки по листам по ${quote(h)}` : null;
  },
  // «одинаковые товары рядом», «собери одинаковых клиентов вместе».
  (s, ctx) => {
    const m = /^(?:(?:собери|поставь|сгруппируй)(?:те)?\s+)?(?:одинаков|повторяющ)[а-яё]*\s+(.+?)\s+(?:рядом|вместе|друг\s+за\s+другом|подряд)$/i.exec(s);
    const h = m && headerOf(m[1], ctx);
    return h ? `сгруппируй строки по ${quote(h)}` : null;
  },
  // «цену в сумму», «скопируй цену в сумму», «значения из цены в сумму».
  (s, ctx) => {
    const m = /^((?:скопируй|копируй|продублируй)(?:те)?\s+)?(?:(?:значения|данные|цифры)\s+)?(?:из\s+)?(.+?)\s+в\s+(.+?)(\s+с\s+заменой|\s+(?:только\s+)?в\s+пустые(?:\s+ячейки)?)?$/i.exec(s);
    if (!m || ctx.sheets.some((x) => stemPhrase(x) === stemPhrase(m[3]))) return null;
    const [a, b] = [headerOf(m[2], ctx), headerOf(m[3], ctx)];
    return a && b && a !== b ? `${m[1] ?? ''}значения из столбца ${quote(a)} в столбец ${quote(b)}${m[4] ?? ''}` : null;
  },
  // «сдвинь пустые в столбце Цена», «столбец Цена без пустот».
  (s) => {
    const m = /^(?:пустые|пустоты|пропуски)(?:\s+ячейки)?\s+(?:в|из)\s+(?:столбце|колонке)\s+(.+?)(?:\s+вверх)?$/i.exec(s);
    return m ? `убери пустые ячейки в столбце ${m[1]}` : null;
  },
  // «поверни таблицу», «транспонируй лист», «строки в столбцы».
  (s, ctx) => {
    if (!/^(?:(?:транспонируй|поверни)(?:те)?\s+(?:всю\s+|весь\s+)?(?:таблицу|лист|всё|все)|(?:преврати\s+)?строки\s+в\s+столбцы|поменяй\s+строки\s+и\s+столбцы(?:\s+местами)?)$/i.test(s)) return null;
    if (!ctx.rows || !ctx.cols) return null;
    return `транспонируй A1:${colToLetters(ctx.cols - 1)}${ctx.rows}`;
  },
  // «лист Архив влево», «лист Архив на 2 вправо».
  (s, ctx) => {
    const m = /^лист\s+(.+?)\s+(?:на\s+(\d+)\s+)?(влево|левее|вправо|правее)(?:\s+на\s+(\d+))?$/i.exec(s);
    if (!m) return null;
    const i = ctx.sheets.findIndex((x) => norm(x) === norm(unquote(m[1])));
    if (i < 0) return null;
    const n = +(m[2] ?? m[4] ?? 1) * (/лев/i.test(m[3]) ? -1 : 1);
    return `лист ${quote(ctx.sheets[i])} на место ${Math.min(ctx.sheets.length, Math.max(1, i + 1 + n))}`;
  },
  // «где остаток меньше 5 в конец» — строки подразумеваются.
  (s) => (/^(?:где|у\s+которых|в\s+которых)\s/i.test(s) ? `строки ${s}` : null),
  // «оплаченные на лист Архив», «строки с молоком в начало»: слово ищется в самой таблице, поэтому
  // правило срабатывает, только если такое значение или слово в ней действительно есть.
  (s, ctx) => {
    const m = new RegExp(`^${COPY}(?:все\\s+)?(?:(${ROWS})\\s+)?(?:со?\\s+)?(.+?)\\s+(${DEST})$`, 'i').exec(s);
    if (!m || /[=<>≥≤≠]/.test(m[3])) return null;
    const words = m[3].replace(new RegExp(`\\s+(?:строки|записи|товары|позиции|заказы)$`, 'i'), '').trim();
    if (headerOf(words, ctx) || words.split(/\s+/).length > 4) return null;
    const hit = ctx.findValue?.(unquote(words));
    if (hit) return `${m[1] ?? ''}строки где ${quote(hit.column)} = ${quote(hit.value)} ${m[4]}`;
    return ctx.hasText?.(unquote(words)) ? `${m[1] ?? ''}строки со словом ${words} ${m[4]}` : null;
  },
  (s) => (/^строки\s+как\s+(?:на|в)\s+лист/i.test(s) ? `расставь ${s}` : null),
  (s) => (/^(?:вставь|вставить|помести)(?:те)?\s+(?=\$?[a-z]{1,3}\$?\d)/i.test(s) ? s.replace(/^\S+\s+/, '') : null),
];

/** Фраза теми словами, которые знают встроенные правила; если ни один оборот не подошёл — без изменений. */
export function rephrase(s: string, ctx: ParseContext): string {
  let out = s.replace(/^(?:скинь|сбрось|убери|вынеси|отправь|выведи|закинь|перебрось|отложи|спрячь)(?:те)?\s+(?=(?:все\s+)?(?:строк|запис|товар|позиц|заказ|нулев|отрицат|перв|последн)[а-яё]*\s)/i, '');
  // Обороты складываются: «второй столбец на первое место» — это два правила подряд.
  for (let i = 0; i < 3; i++) {
    let next: string | null = null;
    for (const r of rules) if ((next = r(out, ctx)) && next !== out) break;
    if (!next || next === out) break;
    out = next;
  }
  return out;
}
