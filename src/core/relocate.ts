// Перенос произвольного набора ячеек с правкой ссылок по правилам Excel («Вырезать → Вставить»):
//  • ссылка следует за ячейками, только если её диапазон целиком внутри перемещаемого блока;
//  • формулы внутри блока продолжают указывать на те же внешние ячейки;
//  • затёртые ячейки в месте вставки подсчитываются для отчёта.
// Используется для moveRange (в т. ч. между листами), swapRanges, transpose и переноса строк на другой лист.
import type { RawCellContent } from 'hyperformula';
import { cellKey, type Rect } from './address';
import { formatRef, rewriteRefs, shiftRelative, type FormulaRef } from './formula-refs';
import type { CellMeta } from './meta';
import { isEmptyContent, type Workbook } from './workbook';

export interface Pos {
  sheet: number;
  row: number;
  col: number;
}

export interface RelocateSpec {
  sources: { sheet: number; rect: Rect }[];
  map: (p: Pos) => Pos;
}

const posKey = (p: Pos) => `${p.sheet}:${p.row}:${p.col}`;
const MAX_REF_AREA = 1_000_000;

export function relocate(wb: Workbook, spec: RelocateSpec): { overwritten: number } {
  const hf = wb.hf;
  // 1. Собираем исходные ячейки и их назначения.
  const src: { from: Pos; to: Pos; content: RawCellContent; meta?: CellMeta }[] = [];
  const srcIndex = new Map<string, Pos>();
  for (const { sheet, rect } of spec.sources) {
    const m = wb.meta.get(sheet)!;
    for (let r = rect.r1; r <= rect.r2; r++) {
      for (let c = rect.c1; c <= rect.c2; c++) {
        const from = { sheet, row: r, col: c };
        if (srcIndex.has(posKey(from))) continue; // прямоугольники источника могут пересекаться
        const to = spec.map(from);
        src.push({ from, to, content: hf.getCellSerialized(from), meta: m.cells.get(cellKey(r, c)) });
        srcIndex.set(posKey(from), to);
      }
    }
  }
  const destKeys = new Set(src.map((s) => posKey(s.to)));

  // 2. Сколько непустых ячеек будет затёрто (место вставки, не занятое самим блоком).
  let overwritten = 0;
  for (const s of src) {
    if (srcIndex.has(posKey(s.to))) continue;
    if (!isEmptyContent(hf.getCellSerialized(s.to))) overwritten++;
  }

  // 3. Правило переноса ссылки.
  const target = (ref: FormulaRef, host: number): number | undefined =>
    ref.sheet === undefined ? host : safeSheetId(wb, ref.sheet);

  const movedRect = (sheet: number, r: Rect): { sheet: number; rect: Rect } | null => {
    const area = (r.r2 - r.r1 + 1) * (r.c2 - r.c1 + 1);
    if (area > MAX_REF_AREA) return null;
    for (let row = r.r1; row <= r.r2; row++)
      for (let col = r.c1; col <= r.c2; col++) if (!srcIndex.has(`${sheet}:${row}:${col}`)) return null;
    const corners = [
      srcIndex.get(`${sheet}:${r.r1}:${r.c1}`)!,
      srcIndex.get(`${sheet}:${r.r2}:${r.c2}`)!,
      srcIndex.get(`${sheet}:${r.r1}:${r.c2}`)!,
      srcIndex.get(`${sheet}:${r.r2}:${r.c1}`)!,
    ];
    if (corners.some((p) => p.sheet !== corners[0].sheet)) return null;
    const nr: Rect = {
      r1: Math.min(...corners.map((p) => p.row)),
      c1: Math.min(...corners.map((p) => p.col)),
      r2: Math.max(...corners.map((p) => p.row)),
      c2: Math.max(...corners.map((p) => p.col)),
    };
    // Образ должен остаться прямоугольником того же размера.
    if ((nr.r2 - nr.r1 + 1) * (nr.c2 - nr.c1 + 1) !== area) return null;
    return { sheet: corners[0].sheet, rect: nr };
  };

  /** Переписывает формулу, которая жила на листе oldHost и теперь живёт на newHost. */
  const rewrite = (formula: string, oldHost: number, newHost: number): string =>
    rewriteRefs(formula, (ref) => {
      const sheet = target(ref, oldHost);
      if (sheet === undefined) return null;
      const moved = movedRect(sheet, ref.rect);
      const finalSheet = moved ? moved.sheet : sheet;
      const rect = moved ? moved.rect : ref.rect;
      if (!moved && oldHost === newHost) return null;
      const needPrefix = ref.sheet !== undefined || finalSheet !== newHost;
      return formatRef({ ...ref, rect }, needPrefix ? wb.sheetName(finalSheet) : undefined);
    });

  // 4. Формулы вне блока, ссылающиеся на него.
  const outside: { at: Pos; text: string }[] = [];
  for (const sheet of wb.order) {
    const data = hf.getSheetSerialized(sheet);
    data.forEach((row, r) =>
      row.forEach((v, c) => {
        if (typeof v !== 'string' || !v.startsWith('=')) return;
        const at = { sheet, row: r, col: c };
        const k = posKey(at);
        if (srcIndex.has(k) || destKeys.has(k)) return;
        const nv = rewrite(v, sheet, sheet);
        if (nv !== v) outside.push({ at, text: nv });
      }),
    );
  }

  // 5. Новое содержимое блока.
  const moved = src.map((s) => ({
    ...s,
    content:
      typeof s.content === 'string' && s.content.startsWith('=') ? rewrite(s.content, s.from.sheet, s.to.sheet) : s.content,
  }));

  wb.mutate(() => {
    for (const s of moved) hf.setCellContents(s.from, null);
    for (const o of outside) hf.setCellContents(o.at, o.text);
    for (const s of moved) hf.setCellContents(s.to, s.content);
  });

  // 6. Оформление, примечания, ссылки и целиком перемещённые объединения.
  for (const s of moved) wb.metaW(s.from.sheet).cells.delete(cellKey(s.from.row, s.from.col));
  for (const s of moved) {
    const m = wb.metaW(s.to.sheet);
    if (s.meta) m.cells.set(cellKey(s.to.row, s.to.col), s.meta);
    else m.cells.delete(cellKey(s.to.row, s.to.col));
  }
  const originals = new Map(spec.sources.map(({ sheet }) => [sheet, wb.meta.get(sheet)!.merges]));
  for (const sheet of originals.keys()) wb.metaW(sheet).merges = [];
  for (const [sheet, ranges] of originals) {
    for (const r of ranges) {
      const mv = movedRect(sheet, r);
      if (!mv) wb.metaW(sheet).merges.push(r);
      else wb.metaW(mv.sheet).merges.push(mv.rect);
    }

  }
  return { overwritten };
}

/** Копирование диапазона: относительные ссылки сдвигаются, оформление копируется. */
export function copyCells(wb: Workbook, from: { sheet: number; rect: Rect }, to: Pos): { overwritten: number } {
  const hf = wb.hf;
  const { rect } = from;
  const dr = to.row - rect.r1;
  const dc = to.col - rect.c1;
  const srcMeta = wb.meta.get(from.sheet)!;
  const items: { at: Pos; content: RawCellContent; meta?: CellMeta }[] = [];
  let overwritten = 0;
  for (let r = rect.r1; r <= rect.r2; r++) {
    for (let c = rect.c1; c <= rect.c2; c++) {
      let content = hf.getCellSerialized({ sheet: from.sheet, row: r, col: c });
      if (typeof content === 'string' && content.startsWith('=')) content = shiftRelative(content, dr, dc);
      const at = { sheet: to.sheet, row: r + dr, col: c + dc };
      const inSrc = at.sheet === from.sheet && r + dr >= rect.r1 && r + dr <= rect.r2 && c + dc >= rect.c1 && c + dc <= rect.c2;
      if (!inSrc && !isEmptyContent(hf.getCellSerialized(at))) overwritten++;
      items.push({ at, content, meta: srcMeta.cells.get(cellKey(r, c)) });
    }
  }
  wb.mutate(() => {
    for (const it of items) hf.setCellContents(it.at, it.content);
  });
  const m = wb.metaW(to.sheet);
  for (const it of items) {
    if (it.meta) m.cells.set(cellKey(it.at.row, it.at.col), structuredClone(it.meta));
    else m.cells.delete(cellKey(it.at.row, it.at.col));
  }
  return { overwritten };
}

function safeSheetId(wb: Workbook, name: string): number | undefined {
  try {
    return wb.sheetId(name);
  } catch {
    return undefined;
  }
}
