// Таблицы из HTML и Word. Нужны только значения и объединения, поэтому хватает прохода по тегам.
import iconv from 'iconv-lite';
import JSZip from 'jszip';
import { OpError } from '../errors';
import { unescapeXml } from './fast-sheet';
import { TextGrid } from './text-grid';

const attr = (tag: string, name: string): string | undefined => {
  const m = new RegExp(`\\s${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)'|([^\\s>]+))`, 'i').exec(tag);
  return m ? (m[1] ?? m[2] ?? m[3]) : undefined;
};

/** Кладёт строки таблицы в лист с учётом rowspan/colspan. */
class Placer {
  row = 0;
  /** До какой строки (не включая) занят столбец объединением сверху. */
  private busy: number[] = [];
  constructor(readonly grid: TextGrid) {}

  put(col: number, text: string, colspan: number, rowspan: number): number {
    while ((this.busy[col] ?? 0) > this.row) col++;
    this.grid.text(this.row, col, text);
    this.grid.merge({ r1: this.row, c1: col, r2: this.row + rowspan - 1, c2: col + colspan - 1 });
    if (rowspan > 1) for (let c = col; c < col + colspan; c++) this.busy[c] = this.row + rowspan;
    return col + colspan;
  }

  endTable(): void {
    this.row = Math.max(this.row, ...this.busy.map((x) => x ?? 0), 0);
    this.busy = [];
  }
}

const NAMED: Record<string, string> = { nbsp: ' ', laquo: '«', raquo: '»', ndash: '–', mdash: '—', copy: '©', reg: '®', deg: '°', euro: '€', hellip: '…', rsquo: '’', lsquo: '‘', ldquo: '“', rdquo: '”', minus: '−', times: '×', shy: '' }; // i18n-ok
const entities = (s: string) => unescapeXml(s.replace(/&([a-z]+);/gi, (m, e: string) => NAMED[e.toLowerCase()] ?? m));

export function decodeHtml(bytes: Uint8Array): string {
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder('utf-16le').decode(bytes);
  const head = Buffer.from(bytes.subarray(0, 4096)).toString('latin1');
  const charset = /charset\s*=\s*["']?([\w-]+)/i.exec(head)?.[1];
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  } catch {
    return iconv.decode(Buffer.from(bytes), charset && iconv.encodingExists(charset) && !/^utf-?8$/i.test(charset) ? charset : 'win1251');
  }
}

interface HtmlRow {
  cells: { text: string; colspan: number; rowspan: number }[];
}

/** Таблицы идут на лист друг под другом: 1С делит один отчёт на несколько <table>, если ширины столбцов разные. */
export function readHtml(bytes: Uint8Array, name: string): TextGrid {
  const html = decodeHtml(bytes).replace(/<!--[\s\S]*?-->|<(script|style|head|title)\b[\s\S]*?<\/\1\s*>/gi, '');
  const place = new Placer(new TextGrid(name));
  // Таблица внутри ячейки — сама таблица данных, внешняя служит только разметкой страницы.
  const stack: { rows: HtmlRow[]; open: boolean }[] = [];
  const emit = (rows: HtmlRow[]) => {
    for (const row of rows) {
      let col = 0;
      for (const c of row.cells) col = place.put(col, c.text, c.colspan, c.rowspan);
      place.row++;
    }
    place.endTable();
  };
  const cell = () => (stack.at(-1)?.open ? stack.at(-1)!.rows.at(-1)?.cells.at(-1) : undefined);
  const span = (tag: string, n: string) => Math.min(Math.max(parseInt(attr(tag, n) ?? '1', 10) || 1, 1), n === 'colspan' ? 1000 : 65_534);
  for (const m of html.matchAll(/<(\/?)([a-z][a-z0-9:]*)((?:"[^"]*"|'[^']*'|[^'">])*)>|[^<]+|</gi)) {
    if (m[2] === undefined) {
      const c = cell();
      if (c) c.text += entities(m[0].replace(/\s+/g, ' '));
      continue;
    }
    const tag = m[2].toLowerCase();
    const top = stack.at(-1);
    if (tag === 'table') {
      if (!m[1]) stack.push({ rows: [], open: false });
      else if (top) {
        stack.pop();
        if (top.rows.some((r) => r.cells.some((c) => c.text.trim())) || stack.length === 0) emit(top.rows);
      }
    } else if (!top) continue;
    else if (tag === 'tr') {
      top.open = false;
      if (!m[1]) top.rows.push({ cells: [] });
    } else if (tag === 'td' || tag === 'th') {
      top.open = !m[1];
      if (m[1]) continue;
      if (!top.rows.length) top.rows.push({ cells: [] });
      top.rows.at(-1)!.cells.push({ text: '', colspan: span(m[3], 'colspan'), rowspan: span(m[3], 'rowspan') });
    } else if (tag === 'br' || (m[1] && (tag === 'p' || tag === 'div'))) {
      const c = cell();
      if (c?.text) c.text += '\n';
    }
  }
  while (stack.length) emit(stack.pop()!.rows); // незакрытые таблицы
  if (place.grid.empty) throw new OpError('noTable');
  return place.grid;
}

/** Word: таблицы и абзацы между ними по порядку. */
export async function readDocx(bytes: Uint8Array, name: string): Promise<TextGrid> {
  const zip = await JSZip.loadAsync(bytes);
  const part = Object.keys(zip.files).find((f) => f.replace(/\\/g, '/').toLowerCase() === 'word/document.xml')!;
  const xml = (await zip.files[part].async('string')).replace(/<w:(del|moveFrom|instrText)\b[^>]*?(?<!\/)>[\s\S]*?<\/w:\1>/g, '');
  const grid = new TextGrid(name);
  let row = 0;
  let depth = 0;
  let col = 0;
  let text = '';
  let colspan = 1;
  let merge: 'start' | 'continue' | null = null;
  let inText = false;
  let tables = 0;
  const open = new Map<number, { r1: number; c2: number; r2: number }>();
  const close = (c: number) => {
    const m = open.get(c);
    if (m) grid.merge({ r1: m.r1, c1: c, r2: m.r2, c2: m.c2 });
    open.delete(c);
  };
  for (const m of xml.matchAll(/<(\/?)w:(\w+)\b([^>]*?)(\/?)>|[^<]+/g)) {
    const [all, end, tag, attrs, self] = m;
    if (tag === undefined) {
      if (inText) text += unescapeXml(all);
      continue;
    }
    if (tag === 't') inText = !end && !self;
    else if (tag === 'tab' && !end && depth === 0) text += ' ';
    else if (tag === 'br' || tag === 'cr') text += '\n';
    else if (tag === 'tbl') {
      depth += end ? -1 : 1;
      if (!end && depth === 1) {
        tables++;
        text = '';
      }
      if (end && depth === 0) {
        for (const c of [...open.keys()]) close(c);
        text = '';
      }
    } else if (depth === 0) {
      if (tag === 'p' && end) {
        if (text.trim()) grid.text(row++, 0, text);
        text = '';
      }
    } else if (depth === 1 && tag === 'tr') {
      if (end) row++;
      else col = 0;
    } else if (depth === 1 && tag === 'gridBefore') col += Number(attr(attrs, 'w:val') ?? 0);
    else if (depth === 1 && tag === 'gridSpan') colspan = Math.max(1, Number(attr(attrs, 'w:val') ?? 1));
    else if (depth === 1 && tag === 'vMerge') merge = attr(attrs, 'w:val') === 'restart' ? 'start' : 'continue';
    else if (tag === 'p' && end) text += '\n';
    else if (depth === 1 && tag === 'tc') {
      if (!end) {
        text = '';
        colspan = 1;
        merge = null;
        continue;
      }
      grid.text(row, col, text);
      const above = open.get(col);
      if (merge === 'continue' && above) above.r2 = row;
      else {
        close(col);
        if (merge === 'start') open.set(col, { r1: row, r2: row, c2: col + colspan - 1 });
        else grid.merge({ r1: row, c1: col, r2: row, c2: col + colspan - 1 });
      }
      col += colspan;
      text = '';
    }
  }
  if (!tables || grid.empty) throw new OpError('noTable');
  return grid;
}
