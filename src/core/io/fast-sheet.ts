// Быстрое чтение ячеек листа xlsx прямо из XML.
//
// ExcelJS разбирает 5 млн ячеек ~9 с, а простой проход по XML — меньше 2 с. Поэтому ячейки
// (значения, формулы, номер стиля, высоты строк) читает этот модуль, а всё остальное — стили,
// объединения, проверки, примечания, ссылки, ширины, условное форматирование — ExcelJS по
// «облегчённой» копии листа без данных (см. readXlsx). Результат обязан совпадать с полным
// разбором ExcelJS — это проверяет тест «быстрое чтение = полное чтение».
import type { RawCellContent } from 'hyperformula';
import { shiftRelative } from '../formula-refs';

export interface ScannedCell {
  row: number;
  col: number;
  /** Исходный XML ячейки — нужен, чтобы ExcelJS прикрепил к ней примечание или ссылку. */
  xml: string;
}

export interface ScannedSheet {
  cells: RawCellContent[][];
  /** Номер стиля (атрибут s) по ключу r * 16384 + c; ячейки без стиля не попадают. */
  styles: Map<number, number>;
  rowHeights: Map<number, number>;
  hiddenRows: Set<number>;
  /** Ячейки, перечисленные в keep, — с исходным XML. */
  kept: ScannedCell[];
  maxRow: number;
  /** Начало и конец <sheetData> в исходном XML. */
  dataStart: number;
  dataEnd: number;
}

export const styleKey = (r: number, c: number) => r * 16384 + c;

const ENTITY: Record<string, string> = { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" };

/** Раскрывает сущности XML: &amp; &lt; &#1234; &#x41;. */
export function unescapeXml(s: string): string {
  if (s.indexOf('&') < 0) return s;
  return s.replace(/&(#x[0-9a-fA-F]+|#\d+|\w+);/g, (m, e: string) => {
    if (e[0] === '#') return String.fromCodePoint(e[1] === 'x' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10));
    return ENTITY[e] ?? m;
  });
}

/** Текст из <t>…</t> внутри элемента (без фонетических подсказок <rPh>). */
function richText(inner: string): string {
  const s = inner.indexOf('<rPh') >= 0 ? inner.replace(/<rPh\b[\s\S]*?<\/rPh>/g, '') : inner;
  let out = '';
  for (const m of s.matchAll(/<t\b[^>]*?(?:\/>|>([\s\S]*?)<\/t>)/g)) out += m[1] ?? '';
  return unescapeXml(out);
}

/** xl/sharedStrings.xml → массив строк. */
export function parseSharedStrings(xml: string): string[] {
  const out: string[] = [];
  for (const m of xml.matchAll(/<si>([\s\S]*?)<\/si>|<si\/>/g)) out.push(m[1] === undefined ? '' : richText(m[1]));
  return out;
}

function attr(attrs: string, name: string): string | undefined {
  const i = attrs.indexOf(` ${name}="`);
  if (i < 0) return undefined;
  const start = i + name.length + 3;
  return attrs.slice(start, attrs.indexOf('"', start));
}

const EXCEL_EPOCH = Date.UTC(1899, 11, 30);

/**
 * Разбирает <sheetData> листа. toText — как превратить строковое значение ячейки в содержимое HF
 * (защита текста, похожего на число или формулу). keep — адреса ячеек, чей XML нужно сохранить.
 * Возвращает null, если лист устроен неожиданно (тогда читаем медленным путём).
 */
export function scanSheet(
  xml: string,
  shared: string[],
  toText: (s: string) => string,
  keep: Set<number>,
): ScannedSheet | null {
  const dataStart = xml.indexOf('<sheetData');
  if (dataStart < 0) return null;
  let dataEnd: number;
  const selfClosed = xml.startsWith('<sheetData/>', dataStart) || xml.startsWith('<sheetData />', dataStart);
  if (selfClosed) dataEnd = xml.indexOf('>', dataStart) + 1;
  else {
    const close = xml.indexOf('</sheetData>', dataStart);
    if (close < 0) return null;
    dataEnd = close + '</sheetData>'.length;
  }
  const res: ScannedSheet = { cells: [], styles: new Map(), rowHeights: new Map(), hiddenRows: new Set(), kept: [], maxRow: -1, dataStart, dataEnd };
  if (selfClosed) return res;

  const data = xml.slice(xml.indexOf('>', dataStart) + 1, dataEnd - '</sheetData>'.length);
  const masters = new Map<string, { f: string; row: number; col: number }>();
  const rowRe = /<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g;
  const cellRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
  // Плотные выгрузки без стилей. Читаем простые ячейки одним проходом, а при первом
  // сложном элементе передаём остаток строки общему разборщику без потери атрибутов.
  const plain = /<c r="([A-Z]{1,3})\d+"(?: t="(s|str|n|b)")?><v>([^<]*)<\/v><\/c>/y;
  let nextRow = 0;
  for (const rm of data.matchAll(rowRe)) {
    const rAttr = attr(rm[1], 'r');
    const r = rAttr ? parseInt(rAttr, 10) - 1 : nextRow;
    if (!Number.isInteger(r) || r<0 || r>=1048576) return null;
    nextRow = r + 1;
    if (/^(1|true)$/.test(attr(rm[1], 'hidden') ?? '')) res.hiddenRows.add(r);
    const ht = attr(rm[1], 'ht');
    if (ht !== undefined) res.rowHeights.set(r, parseFloat(ht));
    if (r > res.maxRow) res.maxRow = r;
    const body = rm[2];
    if (!body) continue;
    const line: RawCellContent[] = (res.cells[r] = []);
    let nextCol = 0;
    let start=0;
    if(!keep.size){
      plain.lastIndex=0;
      for(let m=plain.exec(body);m;m=plain.exec(body)){
        let col=0;
        for(let i=0;i<m[1].length;i++)col=26*col+m[1].charCodeAt(i)-64;
        if(col>16384)return null;
        const v=m[3], type=m[2];
        if(type==='s'){
          const text=shared[parseInt(v,10)];
          line[col-1]=text===undefined?null:toText(text);
        } else if(type==='str')line[col-1]=toText(unescapeXml(v));
        else if(type==='b')line[col-1]=v==='1'||v==='true';
        else {
          const n=Number(v);
          line[col-1]=Number.isNaN(n)?toText(unescapeXml(v)):n;
        }
        nextCol=col;
        start=plain.lastIndex;
      }
    }
    if(start===body.length)continue;
    for (const cm of body.slice(start).matchAll(cellRe)) {
      const a = cm[1];
      const ref = attr(a, 'r');
      let c: number;
      if (ref) {
        let column = 0;
        for (let k = 0; k < ref.length; k++) {
          const letter = (ref.charCodeAt(k) & ~32) - 64;
          if (letter < 1 || letter > 26) break;
          column = column * 26 + letter;
        }
        if (column < 1 || column > 16_384) return null;
        c = column - 1;
      } else c = nextCol;
      nextCol = c + 1;
      const s = attr(a, 's');
      if (s !== undefined && s !== '0') res.styles.set(styleKey(r, c), parseInt(s, 10));
      if (keep.size > 0 && keep.has(styleKey(r, c))) res.kept.push({ row: r, col: c, xml: cm[0] });
      const inner = cm[2];
      if (!inner) continue;
      line[c] = cellValue(a, inner, r, c, shared, toText, masters);
    }
  }
  for (let r = 0; r < res.cells.length; r++) res.cells[r] ??= [];
  return res;
}

function cellValue(
  a: string,
  inner: string,
  r: number,
  c: number,
  shared: string[],
  toText: (s: string) => string,
  masters: Map<string, { f: string; row: number; col: number }>,
): RawCellContent {
  const fm = inner.indexOf('<f') >= 0 ? /<f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/f>)/.exec(inner) : null;
  if (fm) {
    const fa = fm[1];
    const text = fm[2] ? unescapeXml(fm[2]) : '';
    if (attr(fa, 't') === 'shared') {
      const si = attr(fa, 'si') ?? '';
      if (text) {
        masters.set(si, { f: text, row: r, col: c });
        return `=${text}`;
      }
      const m = masters.get(si);
      return m ? `=${shiftRelative(m.f, r - m.row, c - m.col)}` : null;
    }
    return text ? `=${text}` : null;
  }
  const t = attr(a, 't');
  if (t === 'inlineStr') {
    // Обычные текстовые ячейки массовых выгрузок не содержат блоков форматирования.
    if (inner.startsWith('<is><t>') && inner.endsWith('</t></is>')) {
      const text = inner.slice(7, -9);
      if (!text.includes('<')) return toText(unescapeXml(text));
    }
    const is = /<is>([\s\S]*?)<\/is>/.exec(inner);
    return is ? toText(richText(is[1])) : null;
  }
  let v: string;
  if (inner.startsWith('<v>') && inner.endsWith('</v>') && inner.indexOf('<', 3) === inner.length - 4) {
    v = inner.slice(3, -4);
  } else {
    const vm = /<v>([\s\S]*?)<\/v>/.exec(inner);
    if (!vm) return null;
    v = vm[1];
  }
  switch (t) {
    case 's': {
      const str = shared[parseInt(v, 10)];
      return str === undefined ? null : toText(str);
    }
    case 'str':
      return toText(unescapeXml(v));
    case 'b':
      return v === '1' || v === 'true';
    case 'e':
      return unescapeXml(v);
    case 'd':
      return (Date.parse(v) - EXCEL_EPOCH) / 86_400_000;
    default: {
      const n = Number(v);
      return Number.isNaN(n) ? toText(unescapeXml(v)) : n;
    }
  }
}
