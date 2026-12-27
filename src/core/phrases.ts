// i18n-ok-file: грамматика «запомни: … = …» — часть разбора команд, а не текст интерфейса.
//
// «Мои слова и команды»: пользователь учит программу своим выражениям.
//   • команда — вся фраза заменяется другой командой: «закрой день» → «строки где Остаток = 0 на лист Архив».
//     В фразе могут быть места для подстановки: «убери {что} в архив»;
//   • слово — заменяется внутри любой команды: «закупка» → «Цена закупки»;
//   • фраза, выученная у ИИ, хранит готовые шаги (steps) и дальше работает без интернета.
// Раскрытие — только замена текста: выполняют результат обычные правила со всеми проверками.
import { z } from 'zod';
import { untangle } from './commands';
import { OpError } from './errors';
import { norm, stem, unquote } from './words';

export const zPhrase = z.object({
  phrase: z.string().trim().min(1).max(200),
  kind: z.enum(['command', 'word']).default('command'),
  /** Команда или слово, которое подставляется. */
  command: z.string().trim().max(1000).default(''),
  /** Готовые шаги вместо текста (как у рецепта). */
  steps: z.array(z.object({ op: z.string(), params: z.unknown(), description: z.string().default('') })).optional(),
  created: z.string().default(() => new Date().toISOString()),
});
export type Phrase = z.infer<typeof zPhrase>;

const SLOT = /^\{([^{}]+)\}$/;
const SLOTS = /\{([^{}]+)\}/g;

interface Token {
  text: string;
  at: number;
  end: number;
}

/** Слова фразы; название в кавычках и место {…} — одно слово. */
function tokens(s: string): Token[] {
  return [...s.matchAll(/\{[^{}]+\}|«[^»]*»|"[^"]*"|[^\s,;:.!?«"{]+(?:[.,:][^\s,;:.!?«"{]+)*|[^\s]/g)]
    .map((m) => ({ text: m[0], at: m.index, end: m.index + m[0].length }))
    .filter((x) => !/^[,;:.!?]$/.test(x.text));
}

const same = (a: string, b: string) => norm(unquote(a)) === norm(unquote(b)) || (a.length > 3 && b.length > 3 && stem(a) === stem(b));

const slotNames = (s: string) => [...s.matchAll(SLOTS)].map((m) => norm(m[1]));

/** Проверка перед сохранением: понятная ошибка вместо фразы, которая никогда не сработает. */
export function checkPhrase(p: Phrase): void {
  const words = tokens(p.phrase);
  if (!words.some((x) => !SLOT.test(x.text))) throw new OpError('phraseEmpty');
  if (!p.command && !p.steps?.length) throw new OpError('phraseNoCommand', { name: p.phrase });
  if (p.kind === 'word') {
    if (p.phrase.includes('{')) throw new OpError('phraseWordSlot');
    return;
  }
  const have = slotNames(p.phrase);
  if (new Set(have).size !== have.length) throw new OpError('phraseSlotTwice');
  const missing = slotNames(p.command).find((n) => !have.includes(n));
  if (missing) throw new OpError('phraseSlot', { name: missing });
}

/** Подстановки, если фраза подошла целиком; место {…} забирает одно или несколько слов подряд. */
function match(text: string, phrase: string): Map<string, string> | null {
  const t = tokens(text);
  const p = tokens(phrase);
  const go = (i: number, j: number): [string, string][] | null => {
    if (j === p.length) return i === t.length ? [] : null;
    const slot = SLOT.exec(p[j].text);
    if (!slot) return i < t.length && same(t[i].text, p[j].text) ? go(i + 1, j + 1) : null;
    for (let k = i + 1; k <= t.length - (p.length - j - 1); k++) {
      const rest = go(k, j + 1);
      if (rest) return [[norm(slot[1]), text.slice(t[i].at, t[k - 1].end)], ...rest];
    }
    return null;
  };
  const found = go(0, 0);
  return found && new Map(found);
}

/** Точные фразы раньше фраз с подстановками, длинные раньше коротких. */
const byPrecision = (a: Phrase, b: Phrase) =>
  slotNames(a.phrase).length - slotNames(b.phrase).length || tokens(b.phrase).length - tokens(a.phrase).length;

/** Разделители составной команды вне кавычек. */
export function splitCommand(text: string): string[] {
  const parts = [''];
  for (const [i, span] of text.split(/(«[^»]*»|"[^"]*")/).entries()) {
    const bits = i % 2 ? [span] : span.split(/\s*;\s*|\s*,?\s+(?:а\s+)?(?:затем|потом)\s+(?!по\s)/i);
    parts[parts.length - 1] += bits[0];
    parts.push(...bits.slice(1));
  }
  return parts.map((x) => x.trim()).filter(Boolean);
}

/** Слова-замены; текст в кавычках — точное название, его не трогаем. */
function replaceWords(text: string, words: Phrase[]): string {
  let out = text;
  for (const w of [...words].sort(byPrecision)) {
    const want = tokens(w.phrase);
    const have = tokens(out);
    // «закупка» → «Цена закупки»: если пользователь уже написал полное название, второй раз не заменяем.
    const full = tokens(unquote(w.command)).map((x) => x.text);
    const already = (i: number) =>
      full.some((_, k) => i - k >= 0 && full.every((x, n) => have[i - k + n] && same(have[i - k + n].text, x)));
    for (let i = have.length - want.length; i >= 0; i--) {
      if (already(i)) continue;
      if (!want.every((x, k) => !/^[«"]/.test(have[i + k].text) && same(have[i + k].text, x.text))) continue;
      out = out.slice(0, have[i].at) + w.command + out.slice(have[i + want.length - 1].end);
    }
  }
  return out;
}

export type Expanded = { text: string } | { steps: NonNullable<Phrase['steps']>; phrase: string };

const MAX_DEPTH = 8;

/**
 * Команда пользователя → части, в которых его слова заменены на понятные программе.
 * used — сработала хотя бы одна своя фраза или слово.
 */
export function expandPhrases(text: string, phrases: Phrase[]): { parts: Expanded[]; used: boolean } {
  const commands = phrases.filter((p) => p.kind === 'command').sort(byPrecision);
  const words = phrases.filter((p) => p.kind === 'word');
  let used = false;
  const open = (s: string, depth: number): Expanded[] | null => {
    for (const p of commands) {
      const slots = match(s, p.phrase) ?? match(untangle(s), p.phrase);
      if (!slots) continue;
      if (depth >= MAX_DEPTH) throw new OpError('phraseLoop', { name: p.phrase });
      used = true;
      if (p.steps?.length) return [{ steps: p.steps, phrase: p.phrase }];
      const command = p.command.replace(SLOTS, (all, n: string) => slots.get(norm(n)) ?? all);
      return expand(command, depth + 1);
    }
    return null;
  };
  const expand = (s: string, depth: number): Expanded[] => {
    const whole = open(s, depth);
    if (whole) return whole;
    const parts = splitCommand(s);
    if (parts.length > 1) {
      const opened = parts.map((x) => open(x, depth));
      if (opened.some(Boolean)) return parts.flatMap((x, i) => opened[i] ?? [{ text: x }]);
    }
    return [{ text: s }];
  };
  const parts = expand(text.trim(), 0).map((x) => {
    if (!('text' in x) || !words.length) return x;
    const next = replaceWords(x.text, words);
    if (next !== x.text) used = true;
    return { text: next };
  });
  // Соседние тексты снова одна команда: «Цена в конец; отсортируй по Дате».
  const joined: Expanded[] = [];
  for (const x of parts) {
    const last = joined.at(-1);
    if (last && 'text' in last && 'text' in x) last.text += `; ${x.text}`;
    else joined.push({ ...x });
  }
  return { parts: joined, used };
}

/** «запомни: закрой день = …», «запомни слово закупка = Цена закупки», «забудь закрой день». */
export function teaching(text: string): { action: 'learn'; phrase: Pick<Phrase, 'phrase' | 'kind' | 'command'> } | { action: 'forget'; phrase: string } | null {
  const s = text.replace(/\s+/g, ' ').trim();
  const forget = /^забудь\s+(?:(?:фразу|команду|слово)\s+)?(.+)$/i.exec(s);
  if (forget) return { action: 'forget', phrase: unquote(forget[1]) };
  const m = /^(?:запомни|научись|выучи)(?:те)?(?=[\s:,])\s*[:,]?\s*(?:(слово|команду|фразу)\s*:?\s+)?(.+?)\s*(?:=|\s[—–-]\s|\s(?:это|значит|означает)\s)\s*(.+)$/i.exec(s);
  if (!m) return null;
  return { action: 'learn', phrase: { phrase: unquote(m[2]), kind: m[1]?.toLowerCase() === 'слово' ? 'word' : 'command', command: m[3].trim() } };
}

export const samePhrase = (a: string, b: string) => norm(a) === norm(b);
