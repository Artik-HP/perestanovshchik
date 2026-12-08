// Адреса ячеек: преобразование между A1-нотацией и индексами (с нуля).

export interface Rect {
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}

export function colToLetters(col: number): string {
  let s = '';
  let n = col + 1;
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export function lettersToCol(letters: string): number {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

export const COL_LETTERS_RE = /^[A-Za-z]{1,3}$/;

export function parseCell(a1: string): { row: number; col: number } | null {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(a1.trim());
  if (!m) return null;
  return { row: Number(m[2]) - 1, col: lettersToCol(m[1]) };
}

export function parseRect(a1: string): Rect | null {
  const [a, b] = a1.split(':');
  const p = parseCell(a);
  if (!p) return null;
  const q = b ? parseCell(b) : p;
  if (!q) return null;
  return normRect({ r1: p.row, c1: p.col, r2: q.row, c2: q.col });
}

export function normRect(r: Rect): Rect {
  return {
    r1: Math.min(r.r1, r.r2),
    c1: Math.min(r.c1, r.c2),
    r2: Math.max(r.r1, r.r2),
    c2: Math.max(r.c1, r.c2),
  };
}

export function rectToA1(r: Rect): string {
  const a = colToLetters(r.c1) + (r.r1 + 1);
  if (r.r1 === r.r2 && r.c1 === r.c2) return a;
  return `${a}:${colToLetters(r.c2)}${r.r2 + 1}`;
}

/** Разбор адреса с листом: «Лист2!F5», «'Мой лист'!B2:D20», «B2:D20». */
export function parseSheetRange(text: string): { sheet?: string; rect: Rect } | null {
  const m = /^(?:'((?:[^']|'')+)'|([^!']+))!(.+)$/.exec(text.trim());
  if (m) {
    const rect = parseRect(m[3]);
    if (!rect) return null;
    return { sheet: (m[1] ?? m[2]).replace(/''/g, "'").trim(), rect };
  }
  const rect = parseRect(text);
  return rect ? { rect } : null;
}

export function rectContains(outer: Rect, inner: Rect): boolean {
  return inner.r1 >= outer.r1 && inner.r2 <= outer.r2 && inner.c1 >= outer.c1 && inner.c2 <= outer.c2;
}

export function rectsIntersect(a: Rect, b: Rect): boolean {
  return a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2;
}

export const cellKey = (r: number, c: number): string => `${r}:${c}`;
export function parseKey(k: string): [number, number] {
  const i = k.indexOf(':');
  return [Number(k.slice(0, i)), Number(k.slice(i + 1))];
}

/** Имя листа для формулы — всегда в кавычках, это безопасно для кириллицы и пробелов. */
export function quoteSheet(name: string): string {
  return `'${name.replace(/'/g, "''")}'`;
}
