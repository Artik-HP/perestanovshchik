// Слова пользователя в самой таблице: «оплаченные» → столбец «Статус», значение «оплачен».
// Поиск идёт только на этом компьютере: в интернет значения ячеек отсюда не уходят.
import { textMatcher } from './ops/pick';
import { norm, stem } from './words';
import type { Workbook } from './workbook';

/** Больше ячеек не просматриваем: подсказка не должна задерживать команду на огромной таблице. */
const MAX_CELLS = 300_000;

/** «оплаченные», «оплачено», «оплачен» → «оплачен»: слово без окончания и без удвоенной «нн». */
const wordKey = (w: string) => stem(w).replace(/нн$/, 'н'); // i18n-ok: русская морфология
const phraseKey = (s: string) => norm(s).split(' ').map(wordKey).join(' ');

function cells(wb: Workbook, sheet: number, visit: (text: string, col: number) => boolean): void {
  const first = wb.hasHeader(sheet) ? 1 : 0;
  const { rows, cols } = wb.size(sheet);
  let left = MAX_CELLS;
  for (let r = first; r < rows; r++)
    for (let c = 0; c < cols; c++) {
      if (left-- <= 0) return;
      const v = wb.value(sheet, r, c);
      if (typeof v === 'string' && v && visit(v, c)) return;
    }
}

/** Значение таблицы, которое назвал пользователь; null — такого нет или оно встречается в разных столбцах. */
export function findValue(wb: Workbook, sheet: number, word: string): { column: string; value: string } | null {
  if (!wb.hasHeader(sheet)) return null;
  const want = phraseKey(word);
  if (want.length < 3) return null;
  let hit: { col: number; value: string } | null = null;
  let clash = false;
  const start = norm(word).slice(0, 3); // дешёвая проверка перед разбором окончаний
  cells(wb, sheet, (text, col) => {
    if (text.length > 60 || !norm(text).startsWith(start) || phraseKey(text) !== want) return false;
    if (!hit) hit = { col, value: text.trim() };
    // Другой столбец или другое написание, которое условие «=» не поймает, — однозначного ответа нет.
    else if (hit.col !== col || norm(hit.value) !== norm(text)) clash = true;
    return clash;
  });
  if (!hit || clash) return null;
  const { col, value } = hit as { col: number; value: string };
  const headers = wb.headers(sheet);
  const column = headers[col];
  return column && headers.filter((h) => norm(h) === norm(column)).length === 1 ? { column, value } : null;
}

/** Есть ли в таблице такое слово (окончание не важно). */
export function hasText(wb: Workbook, sheet: number, text: string): boolean {
  if (norm(text).length < 3) return false;
  const match = textMatcher(text, false);
  let found = false;
  cells(wb, sheet, (cell) => (found = match(cell)));
  return found;
}

/**
 * Условия «Статус = отгруженные» из плана ИИ → значения, которые в столбце есть на самом деле («Отгружен»).
 * Модель не видит ячеек и пишет слово так, как его сказал пользователь. Замена — только здесь, на компьютере:
 * настоящие значения модели не сообщаются. Если подходящее значение не единственное, условие не меняется.
 */
export function matchValues<T extends { op: string; params: unknown }>(wb: Workbook, calls: T[], active: number): T[] {
  return calls.map((c) => {
    const p = c.params as { sheet?: string; conditions?: { column: string; op: string; value?: unknown }[] } | null;
    if (c.op !== 'moveRowsByCondition' || !Array.isArray(p?.conditions)) return c;
    let sheet = active;
    let changed = false;
    try {
      if (p.sheet) sheet = wb.sheetId(p.sheet);
    } catch {
      return c; // лист появится по ходу плана — его значений ещё нет
    }
    const conditions = p.conditions.map((x) => {
      if ((x?.op !== 'eq' && x?.op !== 'ne') || typeof x.value !== 'string' || !/[a-zа-яёіїєґ]{3}/i.test(x.value)) return x; // i18n-ok
      let col: number;
      try {
        col = wb.resolveColumn(sheet, x.column);
      } catch {
        return x;
      }
      const want = norm(x.value);
      const key = phraseKey(x.value);
      const like = new Map<string, string>();
      let exact = false;
      cells(wb, sheet, (text, c2) => {
        if (c2 !== col) return false;
        if (norm(text) === want) exact = true;
        else if (text.length <= 60 && norm(text).startsWith(want.slice(0, 3)) && phraseKey(text) === key) like.set(norm(text), text.trim());
        return exact;
      });
      if (exact || like.size !== 1) return x;
      changed = true;
      return { ...x, value: [...like.values()][0] };
    });
    return changed ? { ...c, params: { ...p, conditions } } : c;
  });
}
