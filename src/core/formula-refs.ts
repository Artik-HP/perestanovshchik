// Разбор и переписывание ссылок A1 в тексте формулы. Строковые литералы не трогаются.
import { colToLetters, lettersToCol, quoteSheet, type Rect } from './address';


export interface FormulaRef {
  /** Имя листа, если оно указано явно. */
  sheet?: string;
  rect: Rect;
  abs: { r1: boolean; c1: boolean; r2: boolean; c2: boolean };
  isRange: boolean;
}

// [лист!]$A$1[:$B$2]
const REF_RE =
  /(?:(?:'((?:[^']|'')+)'|([A-Za-zА-Яа-яЁё_][\wА-Яа-яЁё.]*))!)?(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?::(\$?)([A-Za-z]{1,3})(\$?)(\d+))?/y;
const WORD_BEFORE = /[\wА-Яа-яЁё.$]/;
const WORD_AFTER = /[\wА-Яа-яЁё(!.$]/;

/**
 * Вызывает fn для каждой ссылки; если fn вернула строку, ссылка заменяется ею.
 */
export function rewriteRefs(formula: string, fn: (ref: FormulaRef) => string | null): string {
  let out = '';
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i];
    if (ch === '"') {
      let j = i + 1;
      while (j < formula.length) {
        if (formula[j] === '"') {
          if (formula[j + 1] === '"') {
            j += 2;
            continue;
          }
          break;
        }
        j++;
      }
      out += formula.slice(i, j + 1);
      i = j + 1;
      continue;
    }
    if (i === 0 || !WORD_BEFORE.test(formula[i - 1])) {
      REF_RE.lastIndex = i;
      const m = REF_RE.exec(formula);
      if (m) {
        const end = REF_RE.lastIndex;
        if (end >= formula.length || !WORD_AFTER.test(formula[end])) {
          const r1 = Number(m[6]) - 1;
          const c1 = lettersToCol(m[4]);
          const isRange = m[10] !== undefined;
          const r2 = isRange ? Number(m[10]) - 1 : r1;
          const c2 = isRange ? lettersToCol(m[8]) : c1;
          const ref: FormulaRef = {
            sheet: m[1] !== undefined ? m[1].replace(/''/g, "'") : m[2],
            rect: { r1, c1, r2, c2 },
            abs: {
              c1: m[3] === '$',
              r1: m[5] === '$',
              c2: isRange ? m[7] === '$' : m[3] === '$',
              r2: isRange ? m[9] === '$' : m[5] === '$',
            },
            isRange,
          };
          const rep = fn(ref);
          out += rep ?? m[0];
          i = end;
          continue;
        }
      }
    }
    out += ch;
    i++;
  }
  return out;
}

/** Текст ссылки. sheetName — если нужен префикс листа. Выход за пределы листа → #REF!. */
export function formatRef(ref: Omit<FormulaRef, 'sheet'>, sheetName?: string): string {
  const { rect: r, abs } = ref;
  if (r.r1 < 0 || r.c1 < 0 || r.r2 < 0 || r.c2 < 0) return '#REF!';
  const prefix = sheetName !== undefined ? `${quoteSheet(sheetName)}!` : '';
  const a = `${abs.c1 ? '$' : ''}${colToLetters(r.c1)}${abs.r1 ? '$' : ''}${r.r1 + 1}`;
  if (!ref.isRange) return prefix + a;
  const b = `${abs.c2 ? '$' : ''}${colToLetters(r.c2)}${abs.r2 ? '$' : ''}${r.r2 + 1}`;
  return `${prefix}${a}:${b}`;
}

/** Сдвиг относительных частей ссылок при копировании (как Ctrl+C / Ctrl+V в Excel). */
export function shiftRelative(formula: string, dr: number, dc: number): string {
  return rewriteRefs(formula, (ref) => {
    const r = ref.rect;
    const moved = {
      ...ref,
      rect: {
        r1: ref.abs.r1 ? r.r1 : r.r1 + dr,
        c1: ref.abs.c1 ? r.c1 : r.c1 + dc,
        r2: ref.abs.r2 ? r.r2 : r.r2 + dr,
        c2: ref.abs.c2 ? r.c2 : r.c2 + dc,
      },
    };
    return formatRef(moved, ref.sheet);
  });
}

const SHEET_PREFIX_RE = /([A-Za-zА-Яа-яЁё_][\wА-Яа-яЁё.]*)!/y;

/**
 * Берёт в кавычки все имена листов перед «!». Excel хранит «Лист1!A2» без кавычек,
 * а HyperFormula разбирает кириллицу в имени листа только в кавычках: «'Лист1'!A2».
 */
export function quoteSheetPrefixes(formula: string): string {
  let out = '';
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i];
    if (ch === '"' || ch === "'") {
      // строковый литерал или уже закавыченное имя листа — копируем как есть
      let j = i + 1;
      while (j < formula.length) {
        if (formula[j] === ch) {
          if (formula[j + 1] === ch) {
            j += 2;
            continue;
          }
          break;
        }
        j++;
      }
      out += formula.slice(i, j + 1);
      i = j + 1;
      continue;
    }
    if (i === 0 || !WORD_BEFORE.test(formula[i - 1])) {
      SHEET_PREFIX_RE.lastIndex = i;
      const m = SHEET_PREFIX_RE.exec(formula);
      if (m) {
        out += `${quoteSheet(m[1])}!`;
        i = SHEET_PREFIX_RE.lastIndex;
        continue;
      }
    }
    out += ch;
    i++;
  }
  return out;
}
