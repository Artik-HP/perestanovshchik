// Отображение значений и формул так, как их показывает русский Excel.
import { DetailedCellError, type CellValue } from 'hyperformula';
import ruRU from 'hyperformula/i18n/languages/ruRU';
import { t } from './i18n';

const EXCEL_EPOCH = Date.UTC(1899, 11, 30);

/** Формат даты/времени: есть токены d/m/y/h/s вне кавычек и квадратных скобок. */
export function isDateFormat(fmt: string | undefined): boolean {
  if (!fmt || /^general$/i.test(fmt)) return false;
  const bare = fmt.split(';')[0].replace(/"[^"]*"/g, '').replace(/\[[^\]]*\]/g, '').replace(/\\./g, '');
  return /[dmyhs]/i.test(bare) && !/[0#?]/.test(bare.replace(/s+\.0+/i, ''));
}

const pad = (n: number, w = 2) => String(n).padStart(w, '0');

export function formatDate(serial: number, fmt: string): string {
  const d = new Date(EXCEL_EPOCH + Math.round(serial * 86_400_000));
  const date = `${pad(d.getUTCDate())}.${pad(d.getUTCMonth() + 1)}.${d.getUTCFullYear()}`;
  const bare = fmt.replace(/"[^"]*"/g, '');
  const hasDate = /[dy]/i.test(bare) || /m/i.test(bare.replace(/[hs][^dy]*m+|m+[^dy]*s/gi, ''));
  const hasTime = /[hs]/i.test(bare);
  const time = `${pad(d.getUTCHours())}:${pad(d.getUTCMinutes())}${/s/i.test(bare) ? ':' + pad(d.getUTCSeconds()) : ''}`;
  if (hasDate && hasTime) return `${date} ${time}`;
  return hasTime ? time : date;
}

const nfCache = new Map<string, Intl.NumberFormat>();
function nf(min: number, max: number, grouping: boolean): Intl.NumberFormat {
  const key = `${min}|${max}|${grouping}`;
  let f = nfCache.get(key);
  if (!f) {
    f = new Intl.NumberFormat('ru-RU', { minimumFractionDigits: min, maximumFractionDigits: max, useGrouping: grouping });
    nfCache.set(key, f);
  }
  const intl = f;
  // Intl ставит неразрывные пробелы; в таблице — обычный пробел, как в русском Excel.
  return { format: (n: number) => intl.format(n).replace(/[  ]/g, ' ') } as Intl.NumberFormat;
}

/** Число по формату Excel (упрощённо: дробные знаки, разделитель тысяч, %, валюта). */
export function formatNumber(n: number, fmt?: string): string {
  if (!fmt || /^general$/i.test(fmt)) {
    // «Общий»: до 10 значащих цифр, без разделителя тысяч.
    if (!Number.isFinite(n)) return String(n);
    const abs = Math.abs(n);
    if (abs !== 0 && (abs >= 1e11 || abs < 1e-9)) return n.toExponential(5).replace('.', ',').replace('e', 'E');
    const digits = Math.max(0, 10 - Math.max(1, Math.floor(Math.log10(abs || 1)) + 1));
    return nf(0, digits, false).format(n).replace('−', '-');
  }
  const sec = fmt.split(';')[0];
  const bare = sec.replace(/"[^"]*"/g, '').replace(/\[[^\]]*\]/g, '');
  const dec = /\.([0#]+)/.exec(bare)?.[1] ?? '';
  const minDec = dec.replace(/#/g, '').length;
  const grouping = /[#0],[#0]/.test(bare);
  const percent = bare.includes('%');
  let s = nf(minDec, dec.length, grouping).format(percent ? n * 100 : n).replace('−', '-');
  if (percent) s += '%';
  if (/₽|р\.|руб/i.test(sec)) s += ' ₽';
  else if (sec.includes('$')) s = `$${s}`;
  else if (sec.includes('€')) s += ' €';
  return s;
}

const ERROR_KEYS: Record<string, string> = {
  '#DIV/0!': 'DIV_BY_ZERO',
  '#N/A': 'NA',
  '#NAME?': 'NAME',
  '#NUM!': 'NUM',
  '#REF!': 'REF',
  '#VALUE!': 'VALUE',
  '#CYCLE!': 'CYCLE',
  '#ERROR!': 'ERROR',
  '#SPILL!': 'SPILL',
};

export function formatError(code: string): string {
  const k = ERROR_KEYS[code];
  return k ? t(`cellError.${k}`) : code;
}

export function formatValue(v: CellValue, numFmt?: string): string {
  if (v === null || v === undefined) return '';
  if (typeof v === 'boolean') return t(v ? 'value.true' : 'value.false');
  if (typeof v === 'number') return isDateFormat(numFmt) ? formatDate(v, numFmt!) : formatNumber(v, numFmt);
  if (v instanceof DetailedCellError) return formatError(v.value);
  if (typeof v === 'object' && 'value' in v) return formatError(String((v as { value: unknown }).value));
  return String(v);
}

const FN_RU: Record<string, string> = ruRU.functions as Record<string, string>;

/**
 * Формула для строки формул: русские имена функций, «;» между аргументами, десятичная запятая.
 * В файл формулы сохраняются в стандартном (английском) виде — эта функция только для показа.
 */
export function formulaToRu(formula: string): string {
  let out = '';
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i];
    if (ch === '"' || ch === "'") {
      let j = i + 1;
      while (j < formula.length && !(formula[j] === ch && formula[j + 1] !== ch)) j += formula[j] === ch ? 2 : 1;
      out += formula.slice(i, j + 1);
      i = j + 1;
      continue;
    }
    const prev = formula[i - 1] ?? '';
    const word = /^[A-Za-z][A-Za-z0-9._]*/.exec(formula.slice(i));
    if (word && !/[\w$.]/.test(prev)) {
      const w = word[0];
      const after = formula[i + w.length];
      if (after === '(' && FN_RU[w.toUpperCase()]) out += FN_RU[w.toUpperCase()];
      else if (/^(TRUE|FALSE)$/i.test(w) && after !== '(' && after !== '!') out += t(/^TRUE$/i.test(w) ? 'value.true' : 'value.false');
      else out += w;
      i += w.length;
      continue;
    }
    const num = /^\d+\.\d+/.exec(formula.slice(i));
    if (num && !/[\w$]/.test(prev)) {
      out += num[0].replace('.', ',');
      i += num[0].length;
      continue;
    }
    out += ch === ',' ? ';' : ch;
    i++;
  }
  return out;
}
