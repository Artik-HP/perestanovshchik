// Табличный документ 1С/BAS (.mxl). Формат закрытый, описания восстановлены сообществом:
//   8.x — заголовок 16 байт и текст в скобочной записи; 7.7 — двоичный поток MFC (версии 6 и 7).
// Читаем значения, объединения, размеры и основное оформление. Незнакомое пропускаем: данные важнее вида.
import iconv from 'iconv-lite';
import { OpError } from '../errors';
import { TextGrid } from './text-grid';

type Node = string | number | Node[] | { id: string };

const isList = (n: Node | undefined): n is Node[] => Array.isArray(n);
const num = (n: Node | undefined): number => (typeof n === 'number' ? n : NaN);

/** Скобочная запись 1С: {…}, числа, "строки" с удвоенными кавычками, GUID без кавычек. */
export function parseBrackets(s: string): Node[] {
  const stack: Node[][] = [[]];
  let i = 0;
  while (i < s.length) {
    const ch = s.charCodeAt(i);
    if (ch === 123) {
      stack.push([]);
      i++;
    } else if (ch === 125) {
      const done = stack.pop()!;
      if (!stack.length) throw new Error('mxl: }');
      stack.at(-1)!.push(done);
      i++;
    } else if (ch === 34) {
      let end = i + 1;
      for (;;) {
        end = s.indexOf('"', end);
        if (end < 0) throw new Error('mxl: "');
        if (s.charCodeAt(end + 1) !== 34) break;
        end += 2;
      }
      stack.at(-1)!.push(s.slice(i + 1, end).replaceAll('""', '"'));
      i = end + 1;
    } else if (ch === 44 || ch <= 32 || ch === 0xfeff) i++;
    else {
      const start = i;
      while (i < s.length && !/[,{}\s]/.test(s[i])) i++;
      const word = s.slice(start, i);
      stack.at(-1)!.push(/^-?\d+(?:\.\d+)?(?:e[+-]?\d+)?$/i.test(word) ? Number(word) : { id: word });
    }
  }
  const root = stack[0][0];
  if (stack.length !== 1 || !isList(root)) throw new Error('mxl: {');
  return root;
}

const bits = (mask: number): number[] => Array.from({ length: 32 }, (_, i) => i).filter((i) => (mask >>> i) & 1);

/** {маска, значения…} → значения по номеру бита. */
function format8(n: Node | undefined): Map<number, number> | null {
  if (!isList(n) || typeof n[0] !== 'number') return null;
  const set = bits(n[0]);
  return n.length === set.length + 1 ? new Map(set.map((b, i) => [b, num(n[i + 1])])) : null;
}

const hex = (rgb: number) => `FF${rgb.toString(16).padStart(6, '0').toUpperCase()}`;
const H_ALIGN: Record<number, string> = { 0: 'left', 2: 'right', 4: 'justify', 6: 'center' };
const V_ALIGN: Record<number, string> = { 0: 'top', 8: 'bottom', 24: 'middle' };

/** «ЧЦ=15; ЧДЦ=2» и «ДФ=dd.MM.yyyy» → формат Excel. */
function numFmt8(s: string): string | undefined {
  const date = /(?:ДФ|DF|ДЛФ|DLF)=/i.test(s); // i18n-ok
  if (date) return /[Hh]|ДЛФ=\w*В|DLF=\w*T/.test(s) ? 'dd.mm.yyyy hh:mm' : 'dd.mm.yyyy'; // i18n-ok
  const m = /(?:ЧДЦ|NFD)=(\d+)/i.exec(s); // i18n-ok
  return m ? `#,##0${+m[1] ? `.${'0'.repeat(Math.min(+m[1], 10))}` : ''}` : undefined;
}

/** {1,1,{"uk","Текст"}} → «Текст». */
function localized(n: Node | undefined): string {
  if (!isList(n)) return '';
  const pair = n.find((x): x is Node[] => isList(x) && x.length >= 2 && typeof x[1] === 'string');
  return pair ? (pair[1] as string) : '';
}

export function readMxl8(bytes: Uint8Array, name: string): TextGrid {
  const start = bytes.indexOf(0x7b);
  if (start < 0) throw new OpError('brokenFile');
  const root = parseBrackets(new TextDecoder('utf-8').decode(bytes.subarray(start)));
  const grid = new TextGrid(name);

  // Строки начинаются с 16-го поля: число строк, затем (номер, формат, число ячеек, (колонка, ячейка)…)…
  let p = 15;
  const next = () => root[p++];
  const count = () => {
    const n = num(next());
    if (!Number.isInteger(n) || n < 0) throw new OpError('brokenFile');
    return n;
  };
  const cells: { r: number; c: number; f: number; typed: boolean }[] = [];
  const typedValues: { r: number; c: number; v: Node[] }[] = [];
  const rowFormats: [number, number][] = [];
  const rows = count();
  for (let i = 0; i < rows; i++) {
    const r = count();
    rowFormats.push([r, count()]);
    const n = count();
    for (let k = 0; k < n; k++) {
      const c = count();
      const cell = next();
      if (r >= 1_048_576 || c >= 16_384) throw new OpError('brokenFile');
      if (!isList(cell)) throw new OpError('brokenFile');
      const mask = num(cell[0]);
      let q = 2;
      const typed = mask & 2 ? cell[q++] : undefined;
      if (mask & 4) q++; // расшифровка
      if (mask & 8) q++; // имя параметра
      const text = mask & 16 ? localized(cell[q]) : '';
      const exact = isList(typed) && ['N', 'D', 'B'].includes(String(typed[0]));
      if (exact) typedValues.push({ r, c, v: typed as Node[] });
      else grid.text(r, c, text || (isList(typed) && typeof typed[1] === 'string' ? typed[1] : ''));
      cells.push({ r, c, f: num(cell[1]), typed: exact });
    }
  }
  for (const { r, c, v } of typedValues) {
    if (v[0] === 'N') grid.value(r, c, Number(v[1]));
    else if (v[0] === 'B') grid.value(r, c, Number(v[1]) !== 0);
    else {
      const d = /^(\d{4})(\d\d)(\d\d)(\d\d)?(\d\d)?(\d\d)?/.exec(String(isList(v[1]) ? '' : typeof v[1] === 'object' ? v[1].id : v[1]));
      if (d && d[1] !== '0001') {
        grid.value(r, c, (Date.UTC(+d[1], +d[2] - 1, +d[3], +(d[4] ?? 0), +(d[5] ?? 0), +(d[6] ?? 0)) - Date.UTC(1899, 11, 30)) / 86_400_000);
        grid.style(r, c, { numFmt: +(d[4] ?? 0) || +(d[5] ?? 0) ? 'dd.mm.yyyy hh:mm' : 'dd.mm.yyyy' });
      }
    }
  }

  // Дальше — вид документа. Ошибка здесь не должна мешать открыть данные.
  try {
    const columns = next();
    p++; // высота листа
    // skip отдельно: в «p += count()» старое p запомнилось бы до того, как count() его сдвинет.
    const skip = (n: number) => void (p += n);
    skip(count()); // группы колонок для отдельных строк
    skip(2 * count()); // какая строка какой группой пользуется
    p++; // наибольший номер рисунка
    skip(count());
    // Группировки и разрывы страниц — разной длины. Объединения — первый список {N, {л,в,п,н,0} × N}.
    const isMerges = (n: Node) =>
      isList(n) && n[0] === n.length - 1 && n.slice(1).every((x) => isList(x) && x.length === 5 && x.every((y) => typeof y === 'number'));
    while (p < root.length && !isMerges(root[p])) p++;
    for (const m of (root[p] as Node[] | undefined)?.slice(1) ?? []) {
      const [c1, r1, c2, r2] = m as number[];
      if (c1 >= 0 && r1 >= 0 && c2 >= c1 && r2 >= r1) grid.merge({ r1, c1, r2, c2 });
    }

    const table = (ok: (n: Node) => boolean): Node[] => {
      for (let i = p; i < root.length; i++) {
        const n = root[i];
        if (typeof n !== 'number' || n < 1 || i + n >= root.length) continue;
        const items = root.slice(i + 1, i + 1 + n);
        if (!items.every(ok)) continue;
        p = i + 1 + n;
        return items;
      }
      return [];
    };
    const formats = table((n) => format8(n) !== null && (n as Node[]).length > 1).map((n) => format8(n)!);
    const fonts = table((n) => isList(n) && n.length >= 17 && typeof n[16] === 'string') as Node[][];
    const dataFormats: string[] = [];
    const dataCount = num(root[p]);
    if (dataCount > 0 && isList(root[p + 1])) for (let i = 0; i < dataCount; i++) dataFormats.push(localized(root[p + 1 + i]));
    const colors = table((n) => isList(n) && n.length === 3 && n[0] === 3 && isList(n[2])) as Node[][];
    const lines = isList(root[5]) ? root[5].filter((n): n is Node[] => isList(n) && n.length === 8) : [];

    const color = (i: number | undefined): { argb: string } | undefined => {
      const c = i === undefined ? undefined : colors[i];
      if (!c || c[1] !== 0) return undefined; // ссылки на стиль конфигурации (фон, текст) — цвета по умолчанию
      const bgr = num((c[2] as Node[])[0]);
      return { argb: hex(((bgr & 0xff) << 16) | (bgr & 0xff00) | ((bgr >> 16) & 0xff)) };
    };
    const border = (i: number | undefined, c: { argb: string } | undefined) => {
      const l = i === undefined ? undefined : lines[i];
      const kind = num(l?.[3]);
      if (!l || !kind) return undefined;
      const style = kind === 3 ? 'double' : kind === 2 ? 'dotted' : kind > 3 ? 'dashed' : (['thin', 'medium', 'thick'][num(l[4]) - 1] ?? 'thin');
      return { style, ...(c && { color: c }) };
    };
    const styleOf = (f: Map<number, number>): Record<string, unknown> => {
      const st: Record<string, unknown> = {};
      const font = fonts[f.get(0) ?? -1];
      const text = color(f.get(10));
      if (font || text) {
        st.font = {
          ...(font && { name: font[16], size: num(font[3]) / 10 }),
          ...(font && num(font[7]) >= 600 && { bold: true }),
          ...(font && num(font[8]) && { italic: true }),
          ...(font && num(font[9]) && { underline: true }),
          ...(font && num(font[10]) && { strike: true }),
          ...(text && { color: text }),
        };
      }
      const bg = color(f.get(11));
      if (bg && bg.argb !== 'FFFFFFFF') st.fill = { type: 'pattern', pattern: 'solid', fgColor: bg };
      const bc = color(f.get(5));
      const sides = Object.entries({ left: 1, top: 2, right: 3, bottom: 4 })
        .map(([side, bit]) => [side, border(f.get(bit), bc)] as const)
        .filter(([, b]) => b);
      if (sides.length) st.border = Object.fromEntries(sides);
      const align = { horizontal: H_ALIGN[f.get(8) ?? -1], vertical: V_ALIGN[f.get(9) ?? -1], wrapText: f.get(14) === 3 || undefined };
      const set = Object.entries(align).filter(([, v]) => v !== undefined);
      if (set.length) st.alignment = Object.fromEntries(set);
      return st;
    };
    const styles = formats.map(styleOf);
    for (const { r, c, f, typed } of cells) {
      const st = styles[f - 1];
      if (!st) continue;
      const fmt = typed ? dataFormats[formats[f - 1].get(24) ?? -1] : undefined;
      const numFmt = fmt && numFmt8(fmt);
      if (Object.keys(st).length || numFmt) grid.style(r, c, { ...st, ...(numFmt && { numFmt }) });
    }
    for (const [r, f] of rowFormats) {
      const h = formats[f - 1]?.get(6);
      if (h) grid.meta.rowHeights.set(r, h / 4);
    }
    if (isList(columns)) {
      for (let i = 4; i + 1 < columns.length; i += 2) {
        const w = formats[num(columns[i + 1]) - 1]?.get(7);
        if (w) grid.meta.colWidths.set(num(columns[i]), w / 8);
      }
    }
  } catch (e) {
    console.warn('mxl:', e instanceof Error ? e.message : String(e));
  }
  return grid;
}

// ───────────── 1С 7.7 ─────────────

const F7 = {
  size: 0x2, bold: 0x4, italic: 0x8, underline: 0x10, left: 0x20, top: 0x40, right: 0x80, bottom: 0x100,
  height: 0x400, width: 0x800, alignH: 0x1000, alignV: 0x2000, background: 0x8000, control: 0x40000,
  data: 0x200000, value: 0x40000000, text: 0x80000000,
} as const;
const BORDER7 = ['', 'dotted', 'thin', 'medium', 'thick', 'double', 'dashed', 'dashed', 'hair', 'mediumDashed'];
/** Первые 16 цветов палитры 7.7 — остальные в отчётах почти не встречаются. */
const PALETTE7 = [0x000000, 0xffffff, 0xff0000, 0x00ff00, 0x0000ff, 0xffff00, 0xff00ff, 0x00ffff, 0x800000, 0x008000, 0x808000, 0x000080, 0x800080, 0x008080, 0x808080, 0xc0c0c0];

interface Cell7 {
  flags: number;
  at: number;
  text: string;
}

export function readMxl7(bytes: Uint8Array, name: string): TextGrid {
  const b = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const orientation = b[11] === 7 ? 2 : 0;
  let p = 25;
  const take = (n: number) => {
    if (n < 0 || p + n > b.length) throw new OpError('brokenFile');
    p += n;
    return p - n;
  };
  const u16 = () => b.readUInt16LE(take(2));
  const i32 = () => b.readInt32LE(take(4));
  const count = () => {
    const n = u16();
    return n === 0xffff ? b.readUInt32LE(take(4)) : n;
  };
  const str = () => {
    let n = b[take(1)];
    if (n === 0xff) n = u16();
    if (n === 0xffff) n = b.readUInt32LE(take(4));
    const at = take(n);
    return iconv.decode(b.subarray(at, at + n), 'win1251');
  };
  const cell = (): Cell7 => {
    const at = take(30);
    take(orientation);
    const flags = b.readUInt32LE(at);
    const text = flags & F7.text ? str() : '';
    if (flags & F7.value) str(); // расшифровка
    if (flags & F7.data) take(count());
    return { flags, at, text };
  };
  /** Словарь MFC: сначала все номера, затем столько же значений. */
  const dict = (read: (index: number) => void) => {
    const keys = Array.from({ length: Math.min(count(), b.length) }, i32);
    if (count() !== keys.length) throw new OpError('brokenFile');
    for (const k of keys) read(k);
  };

  const grid = new TextGrid(name);
  cell(); // свойства всей таблицы
  dict(() => take(60)); // шрифты LOGFONT
  dict(() => str());
  cell(); // колонтитулы
  cell();
  dict((c) => {
    const { flags, at } = cell();
    if (flags & F7.width) grid.meta.colWidths.set(c, b.readUInt16LE(at + 6) / 8);
  });
  dict((r) => {
    const row = cell();
    if (r < 0 || r >= 1_048_576) throw new OpError('brokenFile');
    if (row.flags & F7.height && b.readUInt16LE(row.at + 4)) grid.meta.rowHeights.set(r, b.readUInt16LE(row.at + 4) / 4);
    dict((c) => {
      const { flags, at, text } = cell();
      if (c < 0 || c >= 16_384) throw new OpError('brokenFile');
      grid.text(r, c, text);
      const st: Record<string, unknown> = {};
      const font = {
        ...(flags & F7.size && b.readInt16LE(at + 10) && { size: Math.abs(b.readInt16LE(at + 10)) / 4 }),
        ...(flags & F7.bold && b[at + 12] >= 6 && { bold: true }),
        ...(flags & F7.italic && b[at + 13] && { italic: true }),
        ...(flags & F7.underline && b[at + 14] && { underline: true }),
      };
      if (Object.keys(font).length) st.font = font;
      const sides = ([['left', F7.left, 18], ['top', F7.top, 19], ['right', F7.right, 20], ['bottom', F7.bottom, 21]] as const)
        .filter(([, flag, o]) => flags & flag && BORDER7[b[at + o]])
        .map(([side, , o]) => [side, { style: BORDER7[b[at + o]] }]);
      if (sides.length) st.border = Object.fromEntries(sides);
      const align = {
        ...(flags & F7.alignH && { horizontal: H_ALIGN[b[at + 15] & 0x1f] }),
        ...(flags & F7.alignV && { vertical: V_ALIGN[b[at + 16]] }),
        ...(flags & F7.control && b[at + 26] === 3 && { wrapText: true }),
      };
      if (Object.values(align).some(Boolean)) st.alignment = align;
      const bg = flags & F7.background ? PALETTE7[b[at + 25]] : undefined;
      if (bg !== undefined && bg !== 0xffffff) st.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: hex(bg) } };
      if (Object.keys(st).length) grid.style(r, c, st);
    });
  });

  // Объединения записаны после рисунков, поэтому рисунки надо точно пропустить.
  try {
    for (let n = count(); n > 0; n--) {
      cell();
      const kind = b.readInt32LE(take(40));
      if (kind === 5) {
        take(4);
        take(Math.max(0, i32()));
      } else if (kind === 4) {
        if (b.readInt16LE(take(2)) === -1) {
          take(2);
          take(u16());
        }
        take(18);
        take(Math.max(0, i32()));
      }
    }
    for (let n = count(); n > 0; n--) {
      const [c1, r1, c2, r2] = [i32(), i32(), i32(), i32()];
      if (c1 >= 0 && r1 >= 0 && c2 >= c1 && r2 >= r1) grid.merge({ r1, c1, r2, c2 });
    }
  } catch (e) {
    console.warn('mxl:', e instanceof Error ? e.message : String(e));
  }
  return grid;
}
