// Единственный источник строк — src/i18n/ru.json.
import ru from '../i18n/ru.json';

const strings: Record<string, string> = ru;

export function t(key: string, params: Record<string, string | number> = {}): string {
  const s = strings[key];
  // Отсутствующий ключ — ошибка разработчика, её ловит автотест (критерий 11).
  if (s === undefined) throw new Error(`i18n: нет ключа ${key}`);
  return s.replace(/\{(\w+)\}/g, (_, k: string) => (k in params ? String(params[k]) : `{${k}}`));
}

export function hasKey(key: string): boolean {
  return key in strings;
}

/** «Цена» — название в ёлочках. */
export const q = (s: string): string => `«${s}»`;
