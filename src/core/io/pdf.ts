// Таблица из PDF. В файле нет ячеек — только надписи с координатами и линии. Поэтому:
//   1) по вертикальным и горизонтальным линиям восстанавливаем сетку, надписи раскладываем по клеткам;
//   2) текст вне рамок кладём в столбец под ним, а без сетки столбцы ищем по промежуткам.
// PDF/A-1, -2 и -3 внутри устроены так же и отдельной обработки не требуют.
import { OpError } from '../errors';
import { TextGrid } from './text-grid';

interface Item {
  s: string;
  x1: number;
  x2: number;
  /** Базовая линия; ось Y направлена вниз. */
  y: number;
  h: number;
}
interface Line {
  /** Положение поперёк линии и её концы вдоль. */
  at: number;
  a: number;
  b: number;
}
interface PageData {
  items: Item[];
  v: Line[];
  h: Line[];
}
type Matrix = [number, number, number, number, number, number];

const TOL = 2;
const THIN = 2.5;
const mul = (m: Matrix, n: Matrix): Matrix => [
  m[0] * n[0] + m[2] * n[1], m[1] * n[0] + m[3] * n[1],
  m[0] * n[2] + m[2] * n[3], m[1] * n[2] + m[3] * n[3],
  m[0] * n[4] + m[2] * n[5] + m[4], m[1] * n[4] + m[3] * n[5] + m[5],
];

async function loadPdfjs() {
  // Для текста и линий холст не нужен, а pdf.js при загрузке ждёт, что класс DOMMatrix есть.
  const g = globalThis as Record<string, unknown>;
  g.DOMMatrix ??= class {};
  g.pdfjsWorker ??= await import('pdfjs-dist/legacy/build/pdf.worker.min.mjs' as string);
  return (await import('pdfjs-dist/legacy/build/pdf.min.mjs' as string)) as typeof import('pdfjs-dist');
}

async function readPages(bytes: Uint8Array): Promise<PageData[]> {
  const pdfjs = await loadPdfjs();
  // pdf.js забирает буфер себе — отдаём копию.
  const task = pdfjs.getDocument({ data: new Uint8Array(bytes), verbosity: 0, isEvalSupported: false } as Parameters<typeof pdfjs.getDocument>[0]);
  let doc;
  try {
    doc = await task.promise;
  } catch (e) {
    throw (e as Error).name === 'PasswordException' ? new OpError('encryptedFile') : e;
  }
  const { OPS } = pdfjs;
  const pages: PageData[] = [];
  try {
    for (let n = 1; n <= doc.numPages; n++) {
      const page = await doc.getPage(n);
      const view = page.getViewport({ scale: 1 }).transform as Matrix; // учитывает поворот страницы
      const out: PageData = { items: [], v: [], h: [] };
      for (const it of (await page.getTextContent()).items) {
        if (!('str' in it) || !it.str.trim()) continue;
        const m = mul(view, it.transform as Matrix);
        if (Math.abs(m[1]) > Math.abs(m[0])) continue; // вертикальные надписи на полях
        out.items.push({ s: it.str, x1: m[4], x2: m[4] + it.width, y: m[5], h: Math.hypot(m[2], m[3]) || 8 });
      }

      const ops = await page.getOperatorList();
      let ctm = view;
      const saved: Matrix[] = [];
      const add = (x1: number, y1: number, x2: number, y2: number) => {
        const [w, h] = [Math.abs(x2 - x1), Math.abs(y2 - y1)];
        if (w <= THIN && h > w) out.v.push({ at: (x1 + x2) / 2, a: Math.min(y1, y2), b: Math.max(y1, y2) });
        else if (h <= THIN && w > h) out.h.push({ at: (y1 + y2) / 2, a: Math.min(x1, x2), b: Math.max(x1, x2) });
      };
      ops.fnArray.forEach((fn, i) => {
        const args = ops.argsArray[i];
        if (fn === OPS.save) saved.push(ctm);
        else if (fn === OPS.restore) ctm = saved.pop() ?? view;
        else if (fn === OPS.transform) ctm = mul(ctm, args as Matrix);
        else if (fn === OPS.paintFormXObjectBegin) {
          saved.push(ctm);
          if (args?.[0]) ctm = mul(ctm, args[0] as Matrix);
        } else if (fn === OPS.paintFormXObjectEnd) ctm = saved.pop() ?? view;
        else if (fn === OPS.constructPath && args?.[1]?.[0] && args[0] !== OPS.endPath) {
          const stroke = [OPS.stroke, OPS.closeStroke, OPS.fillStroke, OPS.eoFillStroke, OPS.closeFillStroke, OPS.closeEOFillStroke].includes(args[0]);
          const d = args[1][0] as Float32Array;
          let pts: [number, number][] = [];
          const point = (k: number): [number, number] => [ctm[0] * d[k] + ctm[2] * d[k + 1] + ctm[4], ctm[1] * d[k] + ctm[3] * d[k + 1] + ctm[5]];
          const flush = () => {
            if (pts.length > 1) {
              const xs = pts.map((q) => q[0]);
              const ys = pts.map((q) => q[1]);
              const box = [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)] as const;
              // Линии рамок часто рисуют узкими закрашенными прямоугольниками.
              if (box[2] - box[0] <= THIN || box[3] - box[1] <= THIN) add(...box);
              else if (stroke) for (let q = 1; q < pts.length; q++) add(...pts[q - 1], ...pts[q]);
            }
            pts = [];
          };
          for (let k = 0; k < d.length; ) {
            const op = d[k++];
            if (op === 0) {
              flush();
              pts.push(point(k));
              k += 2;
            } else if (op === 1) {
              pts.push(point(k));
              k += 2;
            } else if (op === 2 || op === 3) {
              flush(); // кривые рамками не бывают
              k += op === 2 ? 6 : 4;
              pts.push(point(k - 2));
            } else if (op === 4) {
              if (pts.length) pts.push(pts[0]);
            } else break;
          }
          flush();
        }
      });
      pages.push(out);
      page.cleanup();
    }
  } finally {
    await task.destroy();
  }
  return pages;
}

/** Близкие координаты → одна (середина группы). */
function cluster(values: number[], tol = TOL): number[] {
  const out: number[][] = [];
  for (const v of [...values].sort((a, b) => a - b)) {
    if (out.length && v - out.at(-1)!.at(-1)! <= tol) out.at(-1)!.push(v);
    else out.push([v]);
  }
  return out.map((g) => g.reduce((s, x) => s + x, 0) / g.length);
}

/** Надписи → строки текста по базовой линии, внутри строки — слева направо. */
function textLines(items: Item[]): Item[][] {
  const out: Item[][] = [];
  for (const it of [...items].sort((a, b) => a.y - b.y)) {
    const last = out.at(-1);
    if (last && it.y - last[0].y <= Math.max(1.5, 0.3 * Math.min(it.h, last[0].h))) last.push(it);
    else out.push([it]);
  }
  return out.map((l) => l.sort((a, b) => a.x1 - b.x1));
}

const joinLine = (line: Item[]): string =>
  line.reduce((s, it, i) => s + (i && it.x1 - line[i - 1].x2 > 0.12 * it.h && !/\s$/.test(s) && !/^\s/.test(it.s) ? ' ' : '') + it.s, '');

const joinCell = (items: Item[]): string => textLines(items).map((l) => joinLine(l).trim()).join(' ');

/** Соседние надписи одной строки склеиваются, широкий промежуток начинает новый столбец. */
function chunks(line: Item[]): Item[] {
  const out: Item[][] = [];
  for (const it of line) {
    const last = out.at(-1)?.at(-1);
    if (last && it.x1 - last.x2 < 0.6 * it.h) out.at(-1)!.push(it);
    else out.push([it]);
  }
  return out.map((g) => ({ ...g[0], s: joinLine(g), x2: g.at(-1)!.x2 }));
}

/** Столбцы по тексту: пересекающиеся по горизонтали куски строк, где кусков больше всего. */
function textColumns(rows: Item[][]): { x1: number; x2: number }[] {
  const max = Math.max(0, ...rows.map((r) => r.length));
  if (max < 2) return [];
  const spans = rows.filter((r) => r.length >= 0.7 * max).flat().map(({ x1, x2 }) => ({ x1, x2 })).sort((a, b) => a.x1 - b.x1);
  const out: { x1: number; x2: number }[] = [];
  for (const s of spans) {
    const last = out.at(-1);
    if (last && s.x1 < last.x2) last.x2 = Math.max(last.x2, s.x2);
    else out.push({ ...s });
  }
  return out;
}

/** Перенос слов внутри ячейки: вплотную стоящие строчки, из которых полная только одна, — это один ряд таблицы. */
function joinWrapped(rows: Item[][], columns: number): Item[][] {
  const blocks: Item[][][] = [];
  for (const r of rows) {
    const last = blocks.at(-1)?.at(-1);
    if (last && r[0].y - last[0].y < 1.3 * Math.min(r[0].h, last[0].h)) blocks.at(-1)!.push(r);
    else blocks.push([r]);
  }
  return blocks.flatMap((b) => (b.length > 1 && b.filter((r) => r.length >= 0.6 * columns).length === 1 ? [b.flat()] : b));
}

export async function readPdf(bytes: Uint8Array, name: string): Promise<{ grid: TextGrid; pages: number }> {
  const pages = await readPages(bytes);
  if (!pages.some((p) => p.items.length)) throw new OpError('pdfNoText');
  const grid = new TextGrid(name);
  // Столбцы общие для всех страниц: продолжение таблицы должно попасть в те же столбцы.
  const X = cluster(pages.flatMap((p) => (p.v.length > 1 && p.h.length > 1 ? p.v.map((l) => l.at) : [])));
  const free = pages.map(() => [] as Item[]);
  const tableRows = pages.map(() => [] as { y: number; cells: { c: number; c2: number; span: number; text: string; items: Item[] }[] }[]);

  if (X.length > 1) {
    pages.forEach((page, pi) => {
      const Y = cluster(page.h.map((l) => l.at));
      const rows = Y.length - 1;
      const cols = X.length - 1;
      const covers = (l: Line, x: number) => l.a - TOL <= x && x <= l.b + TOL;
      const near = (lines: Line[], at: number) => lines.filter((l) => Math.abs(l.at - at) <= TOL + 0.5);
      const vAt = X.map((x) => near(page.v, x));
      const hAt = Y.map((y) => near(page.h, y));
      const vsep = (r: number, i: number) => vAt[i].some((l) => covers(l, (Y[r] + Y[r + 1]) / 2));
      const hsep = (j: number, c: number) => hAt[j].some((l) => covers(l, (X[c] + X[c + 1]) / 2));
      const seen = new Set<number>();
      const left = new Set(page.items);
      const found = new Map<number, (typeof tableRows)[number][number]['cells']>();
      for (let r = 0; r < rows; r++) {
        for (let c = 0; c < cols; c++) {
          if (seen.has(r * cols + c)) continue;
          let c2 = c;
          while (c2 + 1 < cols && !vsep(r, c2 + 1)) c2++;
          let r2 = r;
          const inner = Array.from({ length: c2 - c + 1 }, (_, i) => c + i);
          while (r2 + 1 < rows && inner.every((i) => !hsep(r2 + 1, i))) r2++;
          for (let i = r; i <= r2; i++) for (const j of inner) seen.add(i * cols + j);
          // Область без рамки со всех сторон — не клетка, а просто место на странице.
          if (!vsep(r, c) || !vsep(r, c2 + 1) || !inner.every((i) => hsep(r, i) && hsep(r2 + 1, i))) continue;
          const items = [...left].filter((it) => {
            const x = (it.x1 + it.x2) / 2;
            const y = it.y - 0.3 * it.h;
            return x > X[c] && x < X[c2 + 1] && y > Y[r] && y < Y[r2 + 1];
          });
          for (const it of items) left.delete(it);
          const list = found.get(r) ?? [];
          list.push({ c, c2, span: r2 - r, text: joinCell(items), items });
          found.set(r, list);
        }
      }
      for (let r = 0; r < rows; r++) {
        const cells = found.get(r) ?? [];
        // Строка остаётся и без своих клеток, если её накрывает объединение сверху.
        const covered = [...found].some(([from, list]) => from < r && list.some((x) => from + x.span >= r));
        if (!cells.length && !covered) continue;
        // Между строками данных может не быть линий: три и более одинаковых рядов текста — это строки.
        const split = cells.every((x) => x.span === 0) ? cells.map((x) => textLines(x.items)) : [];
        const filled = split.filter((x) => x.length);
        const same = filled.length > 1 && filled[0].length > 2 && filled.every((x) => x.length === filled[0].length && x.every((l, i) => Math.abs(l[0].y - filled[0][i][0].y) < TOL));
        if (same) {
          filled[0].forEach((l, i) =>
            tableRows[pi].push({ y: l[0].y, cells: cells.map((x, k) => ({ ...x, text: split[k][i] ? joinLine(split[k][i]) : '' })) }),
          );
        } else tableRows[pi].push({ y: Y[r] + 0.1, cells });
      }
      free[pi] = [...left];
    });
  } else pages.forEach((p, pi) => (free[pi] = p.items));

  let freeRows = free.map((items) => textLines(items).map(chunks));
  const columns = X.length > 1 ? X.slice(0, -1).map((x, i) => ({ x1: x, x2: X[i + 1] })) : textColumns(freeRows.flat());
  if (X.length < 2 && columns.length > 2) freeRows = freeRows.map((rows) => joinWrapped(rows, columns.length));
  const columnOf = (it: Item): number => {
    let best = 0;
    let score = -Infinity;
    columns.forEach((c, i) => {
      const overlap = Math.min(it.x2, c.x2) - Math.max(it.x1, c.x1);
      if (overlap > score) [best, score] = [i, overlap];
    });
    return best;
  };

  let row = 0;
  pages.forEach((_, pi) => {
    const rows = [
      ...tableRows[pi].map((r) => ({ y: r.y, cells: r.cells, free: null as Item[] | null })),
      ...freeRows[pi].map((l) => ({ y: l[0].y, cells: [] as (typeof tableRows)[number][number]['cells'], free: l as Item[] | null })),
    ].sort((a, b) => a.y - b.y);
    for (const r of rows) {
      for (const { c, c2, span, text } of r.cells) {
        grid.text(row, c, text);
        grid.merge({ r1: row, c1: c, r2: row + span, c2 });
      }
      if (r.free) {
        // Одиночная надпись — заголовок: ставим слева, а не под серединой страницы.
        const byCol = new Map<number, string>();
        for (const it of r.free) {
          const c = r.free.length === 1 && X.length < 2 ? 0 : columnOf(it);
          byCol.set(c, byCol.has(c) ? `${byCol.get(c)} ${it.s}` : it.s);
        }
        for (const [c, s] of byCol) grid.text(row, c, s);
      }
      row++;
    }
  });
  return { grid, pages: pages.length };
}
