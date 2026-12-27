// i18n-ok-file: грамматика команд обычными словами — русские слова здесь часть разбора, а не текст интерфейса.
//
// Перенос значений между таблицами «своими словами». Вместо одного жёсткого шаблона — разбор по смыслу:
//   1) глагол (перенеси, переложи, скопируй, заполни, подтяни, закинь …) определяет перенос или копирование;
//   2) пометки в любом месте фразы: «туда, где пустая ячейка», «с заменой», «и добавь недостающие строки»;
//   3) ключ — после «по»: «по артикулу», «по совпадению Артикула»; не назван — программа найдёт его сама;
//   4) откуда и куда — по маркерам «из/с/от» и «в/на/для», в любом порядке; место — лист, файл или «магазин Т1»,
//      название файла узнаётся по любому слову из имени («Т1» → sales-order-t1-20260923.xlsx).
import { stripTableExt } from '../shared/formats';
import type { ParseContext, ParseDoc } from './commands';
import type { KeyFill, KeyColumns, SelectiveKeyOptions } from './key-schema';
import { fold, norm, splitList, stemPhrase, unquote } from './words';

export interface Place {
  docId: string;
  sheet: string;
}

export interface ParsedTransfer extends SelectiveKeyOptions {
  from: Place;
  to: Place;
  /** Столбец-ключ; не назван — определяется по данным. */
  key?: KeyColumns;
  fromKey?: KeyColumns;
  columns?: string[];
  fill: KeyFill;
  addMissing: boolean;
  skipDuplicates?: boolean;
  move: boolean;
}

/** Открытые файлы из контекста; если их нет (старые вызовы, тесты) — один текущий файл. */
export function docsOf(ctx: ParseContext): ParseDoc[] {
  if (ctx.docs?.length) return ctx.docs;
  return [
    {
      id: '',
      name: '',
      current: true,
      sheets: ctx.sheets.map((name) => ({ name, rows: ctx.rows ?? 0, cols: ctx.cols ?? 0, headers: name === ctx.sheet ? ctx.headers : [] })),
    },
  ];
}

// ───────── места: лист, файл, «магазин Т1» ─────────

const GENERIC = /^(?:(?:текущ[а-яё]*|эт[а-яё]+|данн[а-яё]+|наш[а-яё]*|тот|той|та)\s+)?(?:лист[а-яё]*|файл[а-яё]*|книг[а-яё]*|магазин[а-яё]*|точк[а-яё]*|таблиц[а-яё]*|документ[а-яё]*|вкладк[а-яё]*|склад[а-яё]*)\s+/i;
const HERE = /^(?:сюда(?:\s+же)?|(?:эт[а-яё]+|текущ[а-яё]+)(?:\s+(?:лист|файл|таблиц|книг|магазин|документ)[а-яё]*)?)$/i;
const OTHER = /^(?:друг[а-яё]+|втор[а-яё]+|соседн[а-яё]+)\s+(?:лист[а-яё]*|файл[а-яё]*|книг[а-яё]*|магазин[а-яё]*|таблиц[а-яё]*|документ[а-яё]*)$/i;

const tokens = (s: string) => fold(s).split(/[^a-z0-9а-яё]+/i).filter(Boolean);
const baseName = (n: string) => stripTableExt(n);

/** Главный лист файла: самый большой (в учебных выгрузках рядом с данными бывают маленькие служебные листы). */
function mainSheet(d: ParseDoc, ctx: ParseContext): string {
  if (d.current) return ctx.sheet;
  return [...d.sheets].sort((a, b) => b.rows * b.cols - a.rows * a.cols)[0]?.name ?? '';
}

function findDoc(text: string, docs: ParseDoc[]): ParseDoc | null {
  const f = fold(text);
  const ft = tokens(text);
  if (!f) return null;
  let best: { d: ParseDoc; score: number }[] = [];
  let top = 0;
  for (const d of docs) {
    if (!d.name) continue;
    const base = fold(baseName(d.name));
    const bt = tokens(baseName(d.name));
    let score = 0;
    if (f === base || f === fold(d.name)) score = 3;
    else if (ft.length > 0 && ft.every((x) => bt.includes(x))) score = 2;
    else if (f.length >= 2 && base.includes(f)) score = 1;
    if (score === 0) continue;
    if (score > top) {
      top = score;
      best = [{ d, score }];
    } else if (score === top) best.push({ d, score });
  }
  return best.length === 1 ? best[0].d : null;
}

function sheetIn(d: ParseDoc, text: string): string | null {
  const exact = d.sheets.find((s) => norm(s.name) === norm(text));
  if (exact) return exact.name;
  const similar = d.sheets.filter(s => fold(s.name) === fold(text));
  if (similar.length === 1) return similar[0].name;
  const byStem = d.sheets.filter((s) => stemPhrase(s.name) === stemPhrase(text));
  return byStem.length === 1 ? byStem[0].name : null;
}

/** «магазина Т1», «файл Т9», «лист Склад», «сюда» → файл и лист; null — такого места нет. */
export function resolvePlace(text: string, ctx: ParseContext, docs = docsOf(ctx)): Place | null {
  const cur = docs.find((d) => d.current) ?? docs[0];
  const t = unquote(text.replace(/[.,;!]+$/, '').trim());
  if (!t) return null;
  if (HERE.test(t)) return { docId: cur.id, sheet: ctx.sheet };
  if (OTHER.test(t)) {
    const others = docs.filter((d) => d !== cur);
    if (others.length === 1) return { docId: others[0].id, sheet: mainSheet(others[0], ctx) };
    return null;
  }
  const stripped = unquote(t.replace(GENERIC, '').trim());
  for (const cand of new Set([t, stripped])) {
    if (!cand) continue;
    // 1) лист открытого файла; 2) файл целиком; 3) лист другого файла (если такое имя одно)
    const own = sheetIn(cur, cand);
    if (own) return { docId: cur.id, sheet: own };
    const d = findDoc(cand, docs);
    if (d) return { docId: d.id, sheet: mainSheet(d, ctx) };
    const elsewhere = docs.filter((x) => x !== cur && sheetIn(x, cand));
    if (elsewhere.length === 1) return { docId: elsewhere[0].id, sheet: sheetIn(elsewhere[0], cand)! };
  }
  return null;
}

// ───────── столбцы ─────────

function headersOfPlace(p: Place, docs: ParseDoc[]): string[] {
  return docs.find((d) => d.id === p.docId)?.sheets.find((s) => s.name === p.sheet)?.headers ?? [];
}

/** Заголовок по тексту: точно, затем по основе слова («Артикулу» → «Артикул»). */
function findHeader(headers: string[], text: string): string | null {
  const n = norm(text);
  const exact = headers.find((h) => h && norm(h) === n);
  if (exact) return exact;
  const st = stemPhrase(text);
  const hits = headers.filter((h) => h && stemPhrase(h) === st);
  return hits.length === 1 ? hits[0] : null;
}

const COLUMN_WORD = /^(?:столбц[а-яё]*|столбец|колонк[а-яё]*|пол[еяю]м?)\s+/i;
const LETTER = /^[a-z]{1,3}$/i;

// ───────── слова-пометки ─────────

const NUMERIC_FILL = /\s*,?\s+(?:в\s+пустые\s+(?:ячейки\s+)?(?:и|или)\s+нул(?:и|евые(?:\s+ячейки)?)|(?:только\s+)?если\s+(?:число|значение|остаток|цена)\s+(?:в\s+источнике\s+)?(больше|выше|меньше|ниже))(?=\s|,|$)/i;
const FILL_ALL = /\s*,?\s*(?:с\s+заменой|замен(?:яя|ив|ить)(?:\s+(?:занятые|имеющиеся|старые))?|перезаписыва[а-яё]*|перезапис[а-яё]*|поверх(?:\s+(?:имеющихся|занятых|старых))?|затирая|не\s+жалея\s+занятых)(?=\s|,|$)/i;
const FILL_EMPTY =
  /\s*,?\s*(?:только\s+)?(?:туда,?\s*(?:где|куда)\s+(?:пусто|пуст[а-яё]+(?:\s+(?:ячейк[а-яё]*|мест[а-яё]*|клетк[а-яё]*|поля|строки))?|нет\s+(?:значени[йя]|данных|цифр|ничего)|не\s+заполнен[а-яё]*|ничего\s+нет|ещё\s+нет\s+(?:значени[йя]|данных))|в\s+пустые(?:\s+(?:ячейки|клетки|места))?|вместо\s+пустых(?:\s+ячеек)?|на\s+место\s+пустых(?:\s+ячеек)?|(?:где|если)\s+(?:там\s+)?пусто|не\s+трогая\s+(?:занятые|заполненные)(?:\s+ячейки)?|не\s+затирая(?:\s+(?:занятые|заполненные|имеющиеся))?|(?:пустые|незаполненные)\s+ячейки)(?=\s|,|$)/i;
const ADD_ROWS = /\s*,?\s*(?:и\s+)?(?:(?:добав[а-яё]*|дописыв[а-яё]*|допиш[а-яё]*|с\s+добавлением)\s+(?:недостающие|отсутствующие|новые|ненайденные)?\s*(?:строки|артикулы|товары|позиции)?|(?:недостающие|отсутствующие|новые)\s+(?:строки|артикулы|товары|позиции))(?=\s|,|$)/i;
const MISSING_THERE = /\s*,?\s*(?:и\s+)?(?:то|все|всё|товары|строки|позиции|артикулы),?\s+(?:чего|которых|которых)\s+(?:там\s+|тут\s+|здесь\s+)?нет(?:\s+(?:в|на)\s+(.+?))?(?=\s*$)/i;
const MOVE_FROM_SOURCE = /\s*,?\s*(?:и\s+)?(?:убери|убрав|очисти|очистив|удали|удалив|очищая|стирая|обнули|обнулив)\s+(?:их\s+|перенесённое\s+|перенесенное\s+)?(?:из\s+источника|в\s+источнике|на\s+исходном\s+листе|с\s+исходного\s+листа|там|в\s+нём|в\s+нем|в\s+первом)(?=\s|,|$)/i;
const KEEP_IN_SOURCE = /\s*,?\s*(?:не\s+(?:убирая|удаляя|стирая|очищая|трогая)(?:\s+(?:их\s+)?(?:из\s+источника|в\s+источнике|источник|оригинал))?|оставив\s+(?:их\s+)?(?:в\s+источнике|там|на\s+месте)|(?:и\s+)?оставь\s+(?:их\s+)?(?:в\s+источнике|там|на\s+месте))(?=\s|,|$)/i;

const KEY_TAIL =
  /\s+(?:по|ориентируясь\s+на|сверяя\s+по|сопоставляя\s+по|сверив\s+по|ключ(?:ом)?|где\s+совпада[а-яё]+|у\s+которых\s+совпада[а-яё]+|с\s+совпадающ[а-яё]+)\s+(?:совпадени[юя]\s+)?(?:(?:ключу|ключом|столбцу|колонке|полю|признаку|значению)\s+)?(.+)$/i;
const SKIP_DUPLICATES = /\s*,?\s*(?:пропуска[йя]\s+повторяющиеся\s+ключи|пропуска[йя]\s+неоднозначные\s+совпадения)(?=\s|,|$)/i;
const ONLY_MISSING = /\s*,?\s*только\s+(?:отсутствующ[а-яё]+|нов[а-яё]+|недостающ[а-яё]+)\s+(?:товар[а-яё]*|позици[а-яё]*|строк[а-яё]*|артикул[а-яё]*)(?=\s|,|$)/i;
const KEEP_FORMULAS = /\s*,?\s*(?:не\s+(?:трогай|трогая|заменяй|заменяя)|сохрани|сохраняя)\s+формулы(?:\s+в\s+получателе)?(?=\s|,|$)/i;
const SOURCE_WHERE = /\s*,?\s+(?:если|где|у\s+которых)\s+в\s+(?:источнике|исходной\s+таблице)\s+(.+)$/i;

const NOUN = '(?:товар[а-яё]*|значени[а-яё]+|данн[а-яё]+|остатк[а-яё]*|позици[а-яё]*|информаци[а-яё]*|цифр[а-яё]*|числ[а-яё]*|строк[а-яё]*)';
const LEADING_NOUNS = new RegExp(`^(?:все\\s+|всю\\s+|всё\\s+)?(?:${NOUN}\\s*)+`, 'i');
const TRAILING_NOUNS = new RegExp(`(?:\\s+(?:все\\s+)?${NOUN})+$`, 'i');
const ONLY_NOUNS = new RegExp(`^(?:все\\s+|всю\\s+|всё\\s+)?(?:${NOUN}\\s*)+$`, 'i');

const MOVE_VERB = /^(?:перенес[а-яё]*|перенести|перемест[а-яё]*|переложи[а-яё]*|перекин[а-яё]*|перетащ[а-яё]*|забер[а-яё]*|отправ[а-яё]*|пришл[а-яё]*|верн[а-яё]*|сдвин[а-яё]*)$/i;
const COPY_VERB_RE =
  /^(?:скопир[а-яё]*|копир[а-яё]*|копи[яю]|заполн[а-яё]*|подтян[а-яё]*|дотян[а-яё]*|подстав[а-яё]*|внес[а-яё]*|внеси|впиш[а-яё]*|вписа[а-яё]*|зали[а-яё]*|влей|влить|вставь[а-яё]*|вставит[а-яё]*|импортир[а-яё]*|синхронизир[а-яё]*|обнов[а-яё]*|положи[а-яё]*|закин[а-яё]*|возьм[а-яё]*|взять|добав[а-яё]*|допиш[а-яё]*|дополн[а-яё]*|перенес[а-яё]*)$/i;
const ADD_VERB = /^(?:добав[а-яё]*|допиш[а-яё]*|дополн[а-яё]*)$/i;

/** Отрезает от строки первое совпадение; возвращает, нашлось ли. */
function cut(state: { body: string }, re: RegExp): RegExpExecArray | null {
  const m = re.exec(state.body);
  if (!m) return null;
  state.body = `${state.body.slice(0, m.index)} ${state.body.slice(m.index + m[0].length)}`.replace(/\s+/g, ' ').trim();
  return m;
}

const cleanPlace = (s: string) => s.replace(/\s+(?:все|всё|всю)$/i, '').replace(TRAILING_NOUNS, '').replace(/\s+/g, ' ').trim();

/**
 * Фраза → перенос значений между таблицами; null — это не перенос (фразу разбирают другие правила).
 * raw — фраза с глаголом: он определяет «перенеси» (источник очищается) или «скопируй» (источник остаётся).
 */
export function parseTransfer(
  raw: string,
  ctx: ParseContext,
  parseFilter: (text: string, headers: string[]) => SelectiveKeyOptions['sourceFilter'] | null,
): ParsedTransfer | null {
  const m = /^(?:пожалуйста,?\s+)?([а-яё]+)\s+(.+)$/i.exec(raw.trim());
  if (!m) return null;
  const verb = m[1];
  const moveVerb = MOVE_VERB.test(verb);
  if (!moveVerb && !COPY_VERB_RE.test(verb)) return null;
  const docs = docsOf(ctx);
  const st = { body: m[2].trim() };
  const sourceWhere = cut(st, SOURCE_WHERE)?.[1];
  const onlyMissing = !!cut(st, ONLY_MISSING);
  const keepFormulas = !!cut(st, KEEP_FORMULAS);

  let fill: KeyFill = 'empty';
  let addMissing = false;
  let move = moveVerb;
  const addVerb = ADD_VERB.test(verb);
  if (addVerb) addMissing = true;

  const there = cut(st, MISSING_THERE);
  if (there) {
    addMissing = true;
    if (there[1]) st.body += ` в ${there[1]}`;
  }
  if (cut(st, ADD_ROWS)) addMissing = true;
  const numeric = cut(st, NUMERIC_FILL);
  if (numeric) {
    const comparison = numeric[1]?.toLowerCase();
    if (!comparison) fill = 'emptyOrZero';
    else fill = comparison === 'больше' || comparison === 'выше' ? 'higher' : 'lower';
  }
  if (cut(st, FILL_ALL)) {
    if (numeric) return null;
    fill = 'all';
  }
  const hadEmpty = !!cut(st, FILL_EMPTY);
  if (cut(st, KEEP_IN_SOURCE)) move = false;
  if (cut(st, MOVE_FROM_SOURCE)) move = true;
  const skipDuplicates = !!cut(st, SKIP_DUPLICATES);
  st.body = st.body.replace(/\s*(?:пожалуйста|плиз)\s*$/i, '').replace(/(^|\s)сюда(?:\s+же)?(?=\s|$)/gi, '$1в этот файл').trim();

  // «добавь строки из листа Архив» без ключа и пометок — это «дописать строки», его разбирает другое правило.
  if (addVerb && !there && !hadEmpty && !onlyMissing && !sourceWhere && !KEY_TAIL.test(st.body) && !/недостающ|отсутствующ/i.test(raw)) return null;

  // Ключ: хвост «по артикулу».
  let keyText: string | undefined;
  const k = KEY_TAIL.exec(st.body);
  if (k) {
    keyText = k[1].replace(/\s+(?:и\s+)?(?:пожалуйста)$/i, '').trim();
    st.body = st.body.slice(0, k.index).trim();
  }

  // Откуда и куда. Маркеры источника: из/с/со/от; получателя: в/во/на/для/к. Порядок любой.
  const SRC = /(?:^|\s)(?:из|с|со|от)\s+/g;
  const DST = /(?:^|\s)(?:в|во|на|для|к)\s+/g;
  let what = '';
  let from: Place | null = null;
  let to: Place | null = null;
  const here = (docs.find((d) => d.current) ?? docs[0]).id;
  const body = st.body;

  /** Хвост после получателя — перечень столбцов источника: «из Т1 в Т9 цену и остаток». */
  const isColumnList = (src: Place, text: string): boolean => {
    const list = text.replace(LEADING_NOUNS, '').replace(/^(?:столбц[а-яё]*|колонк[а-яё]*|поля|полей)\s+/i, '').trim();
    if (!text.trim()) return false;
    if (ONLY_NOUNS.test(text.trim())) return true;
    if (!list || list.split(/\s+/).length > 8) return false;
    const sh = headersOfPlace(src, docs);
    return splitList(list).every((c) => {
      const name = unquote(c.replace(COLUMN_WORD, ''));
      return LETTER.test(name) || !!findHeader(sh, name);
    });
  };
  const tryPair = (head: string, srcText: string, dstText: string | null): boolean => {
    const src = resolvePlace(cleanPlace(srcText), ctx, docs);
    if (!src) return false;
    let dst: Place | null = dstText === null ? { docId: here, sheet: ctx.sheet } : resolvePlace(cleanPlace(dstText), ctx, docs);
    let tail = '';
    if (!dst && dstText !== null) {
      // Получатель с хвостом: пробуем отрезать от конца по слову, пока остаток не станет понятным местом.
      const words = dstText.trim().split(/\s+/);
      for (let i = words.length - 1; i >= 1 && !dst; i--) {
        const t = words.slice(i).join(' ');
        const place = resolvePlace(cleanPlace(words.slice(0, i).join(' ')), ctx, docs);
        if (place && isColumnList(src, t)) {
          dst = place;
          tail = t;
        }
      }
    }
    if (!dst) return false;
    from = src;
    to = dst;
    what = tail ? `${head} ${tail}`.trim() : head;
    return true;
  };
  const matches = (re: RegExp, s: string) => [...s.matchAll(re)].map((x) => ({ at: x.index!, end: x.index! + x[0].length }));

  const srcMarks = matches(SRC, body);
  const dstMarks = matches(DST, body);
  const firstSrc = srcMarks[0]?.at ?? Infinity;
  const firstDst = dstMarks[0]?.at ?? Infinity;
  const tryFromTo = () => {
    for (const s of srcMarks) {
      const rest = body.slice(s.end);
      const head = body.slice(0, s.at).trim();
      for (const d of matches(DST, rest)) if (tryPair(head, rest.slice(0, d.at), rest.slice(d.end))) return true;
      if (tryPair(head, rest, null)) return true;
    }
    return false;
  };
  const tryToFrom = () => {
    for (const d of dstMarks) {
      const rest = body.slice(d.end);
      const head = body.slice(0, d.at).trim();
      for (const s of matches(SRC, rest)) {
        const dstText = rest.slice(0, s.at).replace(/\s+(?:то,?\s*что(?:\s+есть)?|все|всё)$/i, '');
        if (tryPair(head, rest.slice(s.end), dstText)) return true;
      }
      for (const s of matches(/(?:^|\s)то,?\s*что\s+(?:есть\s+)?(?:в|на)\s+/g, rest)) if (tryPair(head, rest.slice(s.end), rest.slice(0, s.at))) return true;
    }
    return false;
  };
  const ok = firstSrc <= firstDst ? tryFromTo() || tryToFrom() : tryToFrom() || tryFromTo();
  if (!ok || !from || !to) return null;
  const src: Place = from;
  const dst: Place = to;
  if (src.docId === dst.docId && src.sheet === dst.sheet) return null;

  // Что переносить: слова до «из» — перечень столбцов; общие слова («значения», «товары») столбцами не считаются.
  let columns: string[] | undefined;
  const list = what.replace(/^(?:всё|все)$/i, '').replace(/^(?:только|лишь)\s+/i, '').replace(LEADING_NOUNS, '').replace(/^(?:столбц[а-яё]*|колонк[а-яё]*|поля|полей)\s+/i, '').trim();
  if (list && !ONLY_NOUNS.test(list) && list.split(/\s+/).length <= 8) {
    const sh = headersOfPlace(src, docs);
    columns = splitList(list).map((c) => {
      const name = unquote(c.replace(COLUMN_WORD, ''));
      if (LETTER.test(name)) return `#${name.toUpperCase()}`;
      return findHeader(sh, name) ?? name;
    });
  }

  // Ключ по заголовкам обеих таблиц.
  let key: KeyColumns | undefined;
  let fromKey: KeyColumns | undefined;
  if (keyText) {
    const refs = splitList(keyText).map((part) => {
      const name = unquote(part.replace(COLUMN_WORD, ''));
      if (LETTER.test(name)) return { to: `#${name.toUpperCase()}`, from: `#${name.toUpperCase()}` };
      const t = findHeader(headersOfPlace(dst, docs), name);
      const s = findHeader(headersOfPlace(src, docs), name);
      return { to: t ?? s ?? name, from: s ?? t ?? name };
    });
    if (refs.length > 0) {
      key = refs.length === 1 ? refs[0].to : refs.map((part) => part.to);
      if (refs.some((part) => part.from !== part.to)) {
        fromKey = refs.length === 1 ? refs[0].from : refs.map((part) => part.from);
      }
    }
  }
  const sourceFilter = sourceWhere ? parseFilter(sourceWhere, headersOfPlace(src, docs)) : undefined;
  if (sourceWhere && !sourceFilter) return null;
  return {
    from: src, to: dst, key, fromKey, columns, fill, addMissing, move,
    ...(skipDuplicates ? { skipDuplicates } : {}),
    ...(onlyMissing ? { onlyMissing } : {}),
    ...(keepFormulas ? { keepFormulas } : {}),
    ...(sourceFilter ? { sourceFilter } : {}),
  };
}

/**
 * Фраза похожа на перенос «из X в Y», но одно из мест не нашлось: возвращает его название, чтобы сказать
 * пользователю, чего именно нет. null — это не такая фраза или не нашлось ни одно место (тогда она вовсе не про перенос).
 * Вызывается только для фраз, которые не разобрал никто другой.
 */
export function findMissingPlace(raw: string, ctx: ParseContext): string | null {
  const m = /^(?:пожалуйста,?\s+)?([а-яё]+)\s+(.+)$/i.exec(raw.trim());
  if (!m || !(MOVE_VERB.test(m[1]) || COPY_VERB_RE.test(m[1]))) return null;
  const docs = docsOf(ctx);
  const st = { body: m[2].trim() };
  for (const re of [SOURCE_WHERE, ONLY_MISSING, KEEP_FORMULAS, NUMERIC_FILL, MISSING_THERE, ADD_ROWS, FILL_ALL, FILL_EMPTY, KEEP_IN_SOURCE, MOVE_FROM_SOURCE, SKIP_DUPLICATES]) cut(st, re);
  const key = KEY_TAIL.exec(st.body);
  const body = key ? st.body.slice(0, key.index).trim() : st.body;
  const pair = /(?:^|\s)(?:из|с|со|от)\s+(.+?)\s+(?:в|во|на|для|к)\s+(.+)$/i.exec(body);
  if (!pair) return null;
  const srcText = cleanPlace(pair[1]);
  const dstWords = cleanPlace(pair[2]).split(/\s+/);
  const srcOk = !!resolvePlace(srcText, ctx, docs);
  // Получатель может быть с хвостом (перечень столбцов): понятным считается любое начало фразы.
  let dstOk = false;
  for (let i = dstWords.length; i >= 1 && !dstOk; i--) dstOk = !!resolvePlace(dstWords.slice(0, i).join(' '), ctx, docs);
  if (srcOk === dstOk) return null;
  // Общее слово («магазин», «файл», «лист») названием не считается: «магазина Т5» → «Т5».
  const shown = (words: string[]) => words.slice(0, 3).join(' ').replace(GENERIC, '').trim();
  return srcOk ? shown(dstWords) : shown(srcText.split(/\s+/));
}
