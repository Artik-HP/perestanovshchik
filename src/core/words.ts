// i18n-ok-file: слова и окончания русского языка — часть грамматики команд, а не текст интерфейса.
//
// Мелкие помощники для разбора команд обычными словами: нормализация, основа слова, кавычки, списки.

export const norm = (s: string) => s.toLowerCase().replace(/ё/ig, 'е').replace(/\s+/ig, ' ').trim();

/** Убирает кавычки вокруг названия: «Цена», "Цена", 'Цена', “Цена”. */
export const unquote = (s: string) => s.trim().replace(/^[«"'“„](.*)[»"'”“]$/is, '$1').trim();

const ENDINGS = ['ами', 'ями', 'ою', 'ею', 'ого', 'его', 'ому', 'ему', 'ыми', 'ими', 'ой', 'ей', 'ом', 'ем', 'ам', 'ям', 'ах', 'ях', 'ов', 'ев', 'ую', 'юю', 'ая', 'яя', 'ое', 'ее', 'ые', 'ие', 'ый', 'ий', 'а', 'я', 'у', 'ю', 'ы', 'и', 'е', 'о', 'ь'];

/** Грубая основа слова: «Количества» → «количеств», «Цену» → «цен». Хватает, чтобы узнать падеж. */
export function stem(word: string): string {
  const w = norm(word);
  for (const e of ENDINGS) if (w.endsWith(e) && w.length - e.length >= 3) return w.slice(0, -e.length);
  return w;
}
export const stemPhrase = (s: string) => norm(s).split(' ').map(stem).join(' ');

/**
 * Ещё более грубый ключ: беглая гласная и мягкие окончания — «остатком» = «Остаток»,
 * «комментария» = «Комментарий», «клиентам» = «Клиент». Годится, только если совпадение единственное.
 */
export const looseKey = (s: string) =>
  stemPhrase(s)
    .split(' ')
    .map((w) => w.replace(/[иьй]+$/, '').replace(/([бвгджзклмнпрстфхцчшщ])[ое]([кцн])$/, '$1$2'))
    .join(' ');

/** «Цена, Количество и C» → ['Цена', 'Количество', 'C'] (названия с запятыми — в кавычках). */
export function splitList(s: string): string[] {
  const out: string[] = [];
  const re = /«[^»]*»|"[^"]*"|[^,]+?(?=\s*,|\s+и\s+|$)/igy;
  let rest = s.trim();
  while (rest) {
    re.lastIndex = 0;
    const m = re.exec(rest);
    if (!m) return [rest];
    out.push(m[0].trim());
    rest = rest.slice(m[0].length).replace(/^\s*(?:,|\s+и\s+)\s*/i, '');
  }
  return out.filter(Boolean);
}

/**
 * Для сравнения названий файлов и листов: буквы кириллицы, похожие на латинские, приводятся к латинским.
 * Так «Т1» (русская «Т») и «t1» (латинская) — одно и то же, как их и видит человек.
 */
const LOOK: Record<string, string> = { а: 'a', в: 'b', е: 'e', ё: 'e', к: 'k', м: 'm', н: 'h', о: 'o', р: 'p', с: 'c', т: 't', у: 'y', х: 'x' };
export const fold = (s: string) => norm(s).replace(/[авеёкмнорстух]/g, (ch) => LOOK[ch]);
