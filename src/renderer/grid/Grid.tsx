// Таблица на canvas с виртуализацией: рисуется только видимая часть, данные подгружаются окнами.
import { forwardRef, useCallback, useEffect, useImperativeHandle, useMemo, useRef } from 'react';
import { colToLetters, rectToA1, type Rect } from '../../core/address';
import { t } from '../../core/i18n';
import type { CellView, SheetLayout, StyleView, Viewport } from '../../service/types';
import { MAX_COL, MAX_ROW, cellSel, colsSel, rowsSel, selCols, selRows, type Cell, type Drop, type Mods, type Sel } from '../actions';
import { Axis, DEFAULT_COL, DEFAULT_ROW, colWidthPx, rowHeightPx } from './axis';

export interface GridHandle {
  scrollToCell(row: number, col: number): void;
  focus(): void;
  /** Центр ячейки в координатах окна (row или col = -1 — заголовок). Для автотестов. */
  pointOf(row: number, col: number): { x: number; y: number };
}

interface Props {
  layout: SheetLayout;
  zoom: number;
  /** Меняется при любом изменении данных — сигнал перезапросить видимую часть. */
  version: string;
  fetch: (rect: Rect) => Promise<Viewport>;
  sel: Sel;
  onSel: (s: Sel) => void;
  mark: { rects: Rect[]; mode: 'cut' | 'copy' } | null;
  onDrop: (d: Drop) => void;
  onHint: (s: string) => void;
  onContextMenu: (x: number, y: number) => void;
}

type Hit = { area: 'corner' | 'colHeader' | 'rowHeader' | 'cell'; row: number; col: number };

interface DragState {
  kind: 'cols' | 'rows' | 'range';
  startX: number;
  startY: number;
  active: boolean;
  cols: number[];
  rows: number[];
  rect: Rect;
  grab: Cell; // смещение точки захвата от левого верхнего угла блока
  drop: Drop | null;
}

interface Cache {
  version: string;
  rect: Rect;
  cells: Map<number, CellView>; // ключ r * 20000 + c
  styles: StyleView[];
  notes: Set<number>;
}

const KEY = (r: number, c: number) => r * 20000 + c;
const EDGE = 4;

function css(name: string): string {
  return getComputedStyle(document.documentElement).getPropertyValue(name).trim();
}

/** Цвет текста на заливке из файла: в тёмной теме светлый текст на светлой заливке не виден. */
function textOn(bg: string, fallback: string): string {
  const m = /^#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(bg);
  if (!m) return fallback;
  const [r, g, b] = m.slice(1).map((x) => parseInt(x, 16));
  return 0.299 * r + 0.587 * g + 0.114 * b > 140 ? '#172038' : '#ffffff';
}

export const Grid = forwardRef<GridHandle, Props>(function Grid(p, ref) {
  const scroller = useRef<HTMLDivElement>(null);
  const canvas = useRef<HTMLCanvasElement>(null);
  const cache = useRef<Cache | null>(null);
  const inflight = useRef<string>('');
  const drag = useRef<DragState | null>(null);
  const selecting = useRef<'cells' | 'rows' | 'cols' | null>(null);
  const props = useRef(p);
  props.current = p;

  const zoom = p.zoom;
  const rowsCount = Math.min(Math.max(p.layout.rows + 200, 1000), MAX_ROW + 1);
  const colsCount = Math.min(Math.max(p.layout.cols + 20, 40), MAX_COL + 1);
  const rows = useMemo(
    () => new Axis(rowsCount, DEFAULT_ROW, new Map(p.layout.rowHeights.map(([i, h]) => [i, rowHeightPx(h)])), zoom),
    [rowsCount, p.layout.rowHeights, zoom],
  );
  const cols = useMemo(
    () => new Axis(colsCount, DEFAULT_COL, new Map(p.layout.colWidths.map(([i, w]) => [i, colWidthPx(w)])), zoom),
    [colsCount, p.layout.colWidths, zoom],
  );
  const headH = Math.round(22 * zoom);
  const headW = Math.round((String(rowsCount).length * 8 + 18) * zoom);

  // ───────── координаты ─────────

  const hitTest = useCallback(
    (x: number, y: number): Hit => {
      const s = scroller.current!;
      const cx = x - headW + s.scrollLeft;
      const cy = y - headH + s.scrollTop;
      const col = cols.indexAt(cx);
      const row = rows.indexAt(cy);
      if (x < headW && y < headH) return { area: 'corner', row: 0, col: 0 };
      if (y < headH) return { area: 'colHeader', row, col };
      if (x < headW) return { area: 'rowHeader', row, col };
      return { area: 'cell', row, col };
    },
    [cols, rows, headH, headW],
  );

  /** Прямоугольник на экране (координаты canvas). */
  const screenRect = useCallback(
    (r: Rect) => {
      const s = scroller.current!;
      const x1 = headW + cols.pos(r.c1) - s.scrollLeft;
      const y1 = headH + rows.pos(r.r1) - s.scrollTop;
      const x2 = headW + cols.pos(Math.min(r.c2, cols.count - 1) + 1) - s.scrollLeft;
      const y2 = headH + rows.pos(Math.min(r.r2, rows.count - 1) + 1) - s.scrollTop;
      return { x: x1, y: y1, w: x2 - x1, h: y2 - y1 };
    },
    [cols, rows, headH, headW],
  );

  // ───────── отрисовка ─────────

  const draw = useCallback(() => {
    const cv = canvas.current;
    const s = scroller.current;
    if (!cv || !s) return;
    const { layout, sel, mark, version } = props.current;
    const W = s.clientWidth;
    const H = s.clientHeight;
    const dpr = window.devicePixelRatio || 1;
    if (cv.width !== Math.round(W * dpr) || cv.height !== Math.round(H * dpr)) {
      cv.width = Math.round(W * dpr);
      cv.height = Math.round(H * dpr);
      cv.style.width = `${W}px`;
      cv.style.height = `${H}px`;
    }
    const ctx = cv.getContext('2d')!;
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);

    const color = {
      bg: css('--grid-bg'),
      line: css('--grid-line'),
      text: css('--grid-text'),
      headBg: css('--head-bg'),
      headText: css('--head-text'),
      headSel: css('--head-sel'),
      selFill: css('--sel-fill'),
      selBorder: css('--sel-border'),
      ghost: css('--drag-ghost'),
      insert: css('--insert-line'),
      note: css('--note-mark'),
    };
    const sx = s.scrollLeft;
    const sy = s.scrollTop;
    const c1 = cols.indexAt(sx);
    const c2 = cols.indexAt(sx + W - headW);
    const r1 = rows.indexAt(sy);
    const r2 = rows.indexAt(sy + H - headH);

    // Подгрузка видимой части с запасом.
    const c = cache.current;
    const need = { r1, c1, r2, c2 };
    if (!c || c.version !== version || need.r1 < c.rect.r1 || need.r2 > c.rect.r2 || need.c1 < c.rect.c1 || need.c2 > c.rect.c2) {
      const want = { r1: Math.max(0, r1 - 60), c1: Math.max(0, c1 - 10), r2: r2 + 60, c2: c2 + 10 };
      const key = `${version}|${want.r1}|${want.c1}|${want.r2}|${want.c2}`;
      if (inflight.current !== key) {
        inflight.current = key;
        props.current.fetch(want).then((vp) => {
          if (inflight.current !== key) return;
          const cells = new Map<number, CellView>();
          for (const cell of vp.cells) cells.set(KEY(cell[0], cell[1]), cell);
          cache.current = { version, rect: want, cells, styles: vp.styles, notes: new Set(vp.notes.map(([r, cc]) => KEY(r, cc))) };
          inflight.current = '';
          draw();
        });
      }
    }

    ctx.fillStyle = color.bg;
    ctx.fillRect(0, 0, W, H);
    const data = cache.current;
    const X = (col: number) => headW + cols.pos(col) - sx;
    const Y = (row: number) => headH + rows.pos(row) - sy;

    // Объединённые ячейки в видимой области.
    const merges = layout.merges.filter((m) => m.r2 >= r1 && m.r1 <= r2 && m.c2 >= c1 && m.c1 <= c2);
    const covered = new Set<number>();
    for (const m of merges)
      for (let r = m.r1; r <= m.r2; r++) for (let cc = m.c1; cc <= m.c2; cc++) if (r !== m.r1 || cc !== m.c1) covered.add(KEY(r, cc));

    ctx.save();
    ctx.beginPath();
    ctx.rect(headW, headH, W - headW, H - headH);
    ctx.clip();

    // Сетка.
    ctx.strokeStyle = color.line;
    ctx.lineWidth = 1;
    ctx.beginPath();
    for (let cc = c1; cc <= c2 + 1; cc++) {
      const x = Math.round(X(cc)) + 0.5;
      ctx.moveTo(x, headH);
      ctx.lineTo(x, H);
    }
    for (let r = r1; r <= r2 + 1; r++) {
      const y = Math.round(Y(r)) + 0.5;
      ctx.moveTo(headW, y);
      ctx.lineTo(W, y);
    }
    ctx.stroke();

    const fontSize = 11 * (4 / 3) * zoom;
    const drawCell = (row: number, col: number, x: number, y: number, w: number, h: number) => {
      const cell = data?.cells.get(KEY(row, col));
      const st = cell && cell[3] >= 0 ? data!.styles[cell[3]] : undefined;
      if (st?.bg || covered.size) {
        ctx.fillStyle = st?.bg ?? color.bg;
        if (st?.bg || merges.some((m) => m.r1 === row && m.c1 === col)) ctx.fillRect(x + 1, y + 1, w - 1, h - 1);
      }
      if (st?.border) {
        const [top, right, bottom, left] = st.border;
        const line = (c: string | undefined, x1: number, y1: number, x2: number, y2: number) => {
          if (!c) return;
          ctx.strokeStyle = c;
          ctx.beginPath();
          ctx.moveTo(x1, y1);
          ctx.lineTo(x2, y2);
          ctx.stroke();
        };
        line(top, x, y + 0.5, x + w, y + 0.5);
        line(right, x + w - 0.5, y, x + w - 0.5, y + h);
        line(bottom, x, y + h - 0.5, x + w, y + h - 0.5);
        line(left, x + 0.5, y, x + 0.5, y + h);
      }
      if (data?.notes.has(KEY(row, col))) {
        ctx.fillStyle = color.note;
        ctx.beginPath();
        ctx.moveTo(x + w - 6 * zoom, y);
        ctx.lineTo(x + w, y);
        ctx.lineTo(x + w, y + 6 * zoom);
        ctx.fill();
      }
      if (!cell || cell[2] === '') return;
      const size = (st?.size ?? 11) * (4 / 3) * zoom;
      ctx.font = `${st?.i ? 'italic ' : ''}${st?.b ? 'bold ' : ''}${size || fontSize}px Calibri, "Segoe UI", Arial, sans-serif`;
      ctx.fillStyle = st?.color ?? (st?.bg ? textOn(st.bg, color.text) : color.text);
      const align = st?.h ?? (cell[4] ? 'right' : 'left');
      const pad = 3 * zoom;
      ctx.save();
      ctx.beginPath();
      ctx.rect(x + 1, y + 1, w - 2, h - 2);
      ctx.clip();
      ctx.textBaseline = st?.v === 'top' ? 'top' : st?.v === 'middle' ? 'middle' : 'bottom';
      const ty = st?.v === 'top' ? y + pad : st?.v === 'middle' ? y + h / 2 : y + h - pad;
      ctx.textAlign = align;
      const tx = align === 'right' ? x + w - pad : align === 'center' ? x + w / 2 : x + pad;
      ctx.fillText(cell[2], tx, ty);
      if (st?.u || st?.s) {
        const m = ctx.measureText(cell[2]);
        const lx = align === 'right' ? tx - m.width : align === 'center' ? tx - m.width / 2 : tx;
        ctx.fillRect(lx, st.u ? ty - 1 : ty - size / 3, m.width, Math.max(1, zoom));
      }
      ctx.restore();
    };

    for (let r = r1; r <= r2; r++) {
      for (let cc = c1; cc <= c2; cc++) {
        if (covered.has(KEY(r, cc))) continue;
        const m = merges.find((mm) => mm.r1 === r && mm.c1 === cc);
        const er = m ? m.r2 : r;
        const ec = m ? m.c2 : cc;
        drawCell(r, cc, X(cc), Y(r), X(ec + 1) - X(cc), Y(er + 1) - Y(r));
      }
    }
    // Объединения, начинающиеся выше или левее видимой области.
    for (const m of merges) {
      if (m.r1 >= r1 && m.c1 >= c1) continue;
      drawCell(m.r1, m.c1, X(m.c1), Y(m.r1), X(m.c2 + 1) - X(m.c1), Y(m.r2 + 1) - Y(m.r1));
    }

    // Выделение.
    for (const r of sel.ranges) {
      const sr = screenRect(r);
      ctx.fillStyle = color.selFill;
      ctx.fillRect(sr.x, sr.y, sr.w, sr.h);
    }
    const last = sel.ranges.at(-1);
    if (last) {
      const sr = screenRect(last);
      ctx.strokeStyle = color.selBorder;
      ctx.lineWidth = 2;
      ctx.strokeRect(sr.x + 1, sr.y + 1, sr.w - 1, sr.h - 1);
      const a = screenRect({ r1: sel.active.row, c1: sel.active.col, r2: sel.active.row, c2: sel.active.col });
      ctx.lineWidth = 1;
      ctx.strokeRect(a.x + 1.5, a.y + 1.5, a.w - 2, a.h - 2);
    }
    // «Бегущие муравьи» вырезанного/скопированного блока.
    if (mark) {
      ctx.setLineDash([5 * zoom, 3 * zoom]);
      ctx.strokeStyle = color.selBorder;
      ctx.lineWidth = 2;
      for (const r of mark.rects) {
        const sr = screenRect(r);
        ctx.strokeRect(sr.x + 1, sr.y + 1, sr.w - 2, sr.h - 2);
      }
      ctx.setLineDash([]);
    }
    // Перетаскивание: полупрозрачная копия и подсвеченное место вставки.
    const d = drag.current;
    if (d?.active && d.drop) {
      const dp = d.drop;
      ctx.fillStyle = color.ghost;
      ctx.strokeStyle = color.insert;
      if (dp.kind === 'range') {
        const sr = screenRect({
          r1: dp.to.row,
          c1: dp.to.col,
          r2: dp.to.row + d.rect.r2 - d.rect.r1,
          c2: dp.to.col + d.rect.c2 - d.rect.c1,
        });
        ctx.fillRect(sr.x, sr.y, sr.w, sr.h);
        ctx.lineWidth = 2;
        ctx.setLineDash(dp.mods.ctrl ? [4, 3] : []);
        ctx.strokeRect(sr.x + 1, sr.y + 1, sr.w - 2, sr.h - 2);
        ctx.setLineDash([]);
      } else if (dp.mods.ctrl || dp.mods.alt) {
        const n = dp.kind === 'cols' ? dp.cols.length : dp.rows.length;
        const sr =
          dp.kind === 'cols'
            ? screenRect({ r1: 0, c1: dp.before, r2: rows.count - 1, c2: dp.before + n - 1 })
            : screenRect({ r1: dp.before, c1: 0, r2: dp.before + n - 1, c2: cols.count - 1 });
        ctx.fillRect(sr.x, sr.y, sr.w, sr.h);
      } else {
        ctx.fillStyle = color.insert;
        if (dp.kind === 'cols') ctx.fillRect(X(dp.before) - 2, headH, 4, H);
        else ctx.fillRect(headW, Y(dp.before) - 2, W, 4);
      }
    }
    ctx.restore();

    // Заголовки столбцов и строк.
    const selColsSet = new Set(selCols(sel, c2 + 1).filter((x) => x >= c1));
    const selRowsSet = new Set(selRows(sel, r2 + 1).filter((x) => x >= r1));
    ctx.font = `${12 * zoom}px "Segoe UI", Arial, sans-serif`;
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.fillStyle = color.headBg;
    ctx.fillRect(0, 0, W, headH);
    ctx.fillRect(0, 0, headW, H);
    for (let cc = c1; cc <= c2; cc++) {
      const x = X(cc);
      const w = cols.size(cc);
      if (selColsSet.has(cc)) {
        ctx.fillStyle = color.headSel;
        ctx.fillRect(x, 0, w, headH);
      }
      ctx.fillStyle = color.headText;
      if (x + w > headW) ctx.fillText(colToLetters(cc), x + w / 2, headH / 2);
    }
    for (let r = r1; r <= r2; r++) {
      const y = Y(r);
      const h = rows.size(r);
      if (selRowsSet.has(r)) {
        ctx.fillStyle = color.headSel;
        ctx.fillRect(0, y, headW, h);
      }
      ctx.fillStyle = color.headText;
      if (y + h > headH) ctx.fillText(String(r + 1), headW / 2, y + h / 2);
    }
    ctx.strokeStyle = color.line;
    ctx.lineWidth = 1;
    ctx.beginPath();
    for (let cc = c1; cc <= c2 + 1; cc++) {
      const x = Math.round(X(cc)) + 0.5;
      if (x < headW) continue;
      ctx.moveTo(x, 0);
      ctx.lineTo(x, headH);
    }
    for (let r = r1; r <= r2 + 1; r++) {
      const y = Math.round(Y(r)) + 0.5;
      if (y < headH) continue;
      ctx.moveTo(0, y);
      ctx.lineTo(headW, y);
    }
    ctx.moveTo(0, headH + 0.5);
    ctx.lineTo(W, headH + 0.5);
    ctx.moveTo(headW + 0.5, 0);
    ctx.lineTo(headW + 0.5, H);
    ctx.stroke();
    ctx.fillStyle = color.headBg;
    ctx.fillRect(0, 0, headW, headH);
  }, [cols, rows, headH, headW, screenRect, zoom]);

  useEffect(() => {
    draw();
  });

  useEffect(() => {
    const s = scroller.current!;
    const ro = new ResizeObserver(() => draw());
    ro.observe(s);
    const media = window.matchMedia(`(resolution: ${window.devicePixelRatio}dppx)`);
    media.addEventListener('change', draw);
    return () => {
      ro.disconnect();
      media.removeEventListener('change', draw);
    };
  }, [draw]);

  useImperativeHandle(
    ref,
    () => ({
      focus: () => scroller.current?.focus(),
      pointOf(row, col) {
        const s = scroller.current!;
        const b = s.getBoundingClientRect();
        const x = col < 0 ? headW / 2 : headW + cols.pos(col) - s.scrollLeft + cols.size(col) / 2;
        const y = row < 0 ? headH / 2 : headH + rows.pos(row) - s.scrollTop + rows.size(row) / 2;
        return { x: b.left + x, y: b.top + y };
      },
      scrollToCell(row, col) {
        const s = scroller.current!;
        const x = cols.pos(col);
        const y = rows.pos(row);
        const vw = s.clientWidth - headW;
        const vh = s.clientHeight - headH;
        if (x < s.scrollLeft) s.scrollLeft = x;
        else if (x + cols.size(col) > s.scrollLeft + vw) s.scrollLeft = x + cols.size(col) - vw;
        if (y < s.scrollTop) s.scrollTop = y;
        else if (y + rows.size(row) > s.scrollTop + vh) s.scrollTop = y + rows.size(row) - vh;
      },
    }),
    [cols, rows, headH, headW],
  );

  // ───────── мышь ─────────

  const local = (e: { clientX: number; clientY: number }) => {
    const b = canvas.current!.getBoundingClientRect();
    return { x: e.clientX - b.left, y: e.clientY - b.top };
  };

  /** Можно ли начать перетаскивание из этой точки: край выделения или выделенный заголовок. */
  const dragSourceAt = (x: number, y: number, hit: Hit): DragState | null => {
    const { sel, layout } = props.current;
    const base = { startX: x, startY: y, active: false, drop: null, cols: [] as number[], rows: [] as number[] };
    if (hit.area === 'colHeader' && sel.kind === 'cols' && selCols(sel, MAX_COL + 1).includes(hit.col)) {
      return { ...base, kind: 'cols', cols: selCols(sel, MAX_COL + 1), rect: sel.ranges[0], grab: { row: 0, col: 0 } };
    }
    if (hit.area === 'rowHeader' && sel.kind === 'rows' && selRows(sel, MAX_ROW + 1).includes(hit.row)) {
      return { ...base, kind: 'rows', rows: selRows(sel, MAX_ROW + 1), rect: sel.ranges[0], grab: { row: 0, col: 0 } };
    }
    if (hit.area !== 'cell') return null;
    for (const r of sel.ranges) {
      const sr = screenRect(r);
      const inX = x >= sr.x - EDGE && x <= sr.x + sr.w + EDGE;
      const inY = y >= sr.y - EDGE && y <= sr.y + sr.h + EDGE;
      const nearEdge =
        inX && inY && (Math.abs(x - sr.x) <= EDGE || Math.abs(x - sr.x - sr.w) <= EDGE || Math.abs(y - sr.y) <= EDGE || Math.abs(y - sr.y - sr.h) <= EDGE);
      if (!nearEdge) continue;
      if (sel.kind === 'cols') return { ...base, kind: 'cols', cols: selCols(sel, MAX_COL + 1), rect: r, grab: { row: 0, col: 0 } };
      if (sel.kind === 'rows') return { ...base, kind: 'rows', rows: selRows(sel, MAX_ROW + 1), rect: r, grab: { row: 0, col: 0 } };
      if (sel.ranges.length > 1) return null; // несколько диапазонов мышью не перетаскиваются — только Ctrl+X/Ctrl+V
      const rect = { r1: r.r1, c1: r.c1, r2: Math.min(r.r2, Math.max(layout.rows - 1, r.r1)), c2: Math.min(r.c2, Math.max(layout.cols - 1, r.c1)) };
      return {
        ...base,
        kind: 'range',
        rect,
        grab: { row: Math.max(0, Math.min(hit.row, rect.r2) - rect.r1), col: Math.max(0, Math.min(hit.col, rect.c2) - rect.c1) },
      };
    }
    return null;
  };

  const hint = (d: DragState): string => {
    const dp = d.drop;
    if (!dp) return '';
    if (dp.kind === 'cols') {
      const what = d.cols.map(colToLetters).join(', ');
      const n = d.cols.length;
      if (dp.mods.alt) return t('hint.swapCols', { what, target: colToLetters(dp.before) });
      if (dp.mods.ctrl) return t('hint.copyCols', { what, target: colToLetters(dp.before) });
      if (dp.before >= props.current.layout.cols) return t(n === 1 ? 'hint.colEnd' : 'hint.colsEnd', { what });
      return t(n === 1 ? 'hint.colBefore' : 'hint.colsBefore', { what, target: colToLetters(dp.before) });
    }
    if (dp.kind === 'rows') {
      const what = d.rows.map((r) => r + 1).join(', ');
      const n = d.rows.length;
      if (dp.mods.alt) return t('hint.swapRows', { what, target: String(dp.before + 1) });
      if (dp.mods.ctrl) return t('hint.copyRows', { what, target: String(dp.before + 1) });
      if (dp.before >= props.current.layout.rows) return t(n === 1 ? 'hint.rowEnd' : 'hint.rowsEnd', { what });
      return t(n === 1 ? 'hint.rowBefore' : 'hint.rowsBefore', { what, target: String(dp.before + 1) });
    }
    const target = rectToA1({ r1: dp.to.row, c1: dp.to.col, r2: dp.to.row + d.rect.r2 - d.rect.r1, c2: dp.to.col + d.rect.c2 - d.rect.c1 });
    const what = rectToA1(d.rect);
    if (dp.mods.alt) return t('hint.swapRange', { what, target });
    if (dp.mods.ctrl) return t('hint.copyRange', { what, target });
    if (dp.mods.shift) return t('hint.shiftRange', { what, target });
    return t('hint.moveRange', { what, target });
  };

  const updateDrop = (d: DragState, x: number, y: number, mods: Mods) => {
    const s = scroller.current!;
    const cx = x - headW + s.scrollLeft;
    const cy = y - headH + s.scrollTop;
    if (d.kind === 'cols') d.drop = { kind: 'cols', cols: d.cols, before: mods.ctrl || mods.alt ? cols.indexAt(cx) : cols.boundaryAt(cx), mods };
    else if (d.kind === 'rows') d.drop = { kind: 'rows', rows: d.rows, before: mods.ctrl || mods.alt ? rows.indexAt(cy) : rows.boundaryAt(cy), mods };
    else d.drop = { kind: 'range', rect: d.rect, to: { row: Math.max(0, rows.indexAt(cy) - d.grab.row), col: Math.max(0, cols.indexAt(cx) - d.grab.col) }, mods };
    props.current.onHint(hint(d));
    // Автопрокрутка у краёв.
    const W = s.clientWidth;
    const H = s.clientHeight;
    if (x > W - 20) s.scrollLeft += 20;
    else if (x < headW + 10 && s.scrollLeft > 0) s.scrollLeft -= 20;
    if (y > H - 20) s.scrollTop += 20;
    else if (y < headH + 10 && s.scrollTop > 0) s.scrollTop -= 20;
    draw();
  };

  const extend = (hit: Hit, kind: 'cells' | 'rows' | 'cols', additive: boolean, fromAnchor: boolean) => {
    const { sel, onSel } = props.current;
    const row = Math.max(0, hit.row);
    const col = Math.max(0, hit.col);
    const anchor = fromAnchor ? sel.anchor : { row, col };
    let rect: Rect;
    if (kind === 'cols') rect = { r1: 0, r2: MAX_ROW, c1: Math.min(anchor.col, col), c2: Math.max(anchor.col, col) };
    else if (kind === 'rows') rect = { c1: 0, c2: MAX_COL, r1: Math.min(anchor.row, row), r2: Math.max(anchor.row, row) };
    else rect = { r1: Math.min(anchor.row, row), c1: Math.min(anchor.col, col), r2: Math.max(anchor.row, row), c2: Math.max(anchor.col, col) };
    const keep = additive && sel.kind === kind ? sel.ranges.slice(0, fromAnchor ? -1 : undefined) : [];
    onSel({ kind, ranges: [...keep, rect], active: fromAnchor ? sel.active : { row, col }, anchor });
  };

  const onMouseDown = (e: React.MouseEvent) => {
    if (e.button === 1) return;
    scroller.current!.focus();
    const { x, y } = local(e);
    const hit = hitTest(x, y);
    const { sel, onSel, onContextMenu } = props.current;
    if (e.button === 2) {
      const inside = sel.ranges.some((r) => hit.row >= r.r1 && hit.row <= r.r2 && hit.col >= r.c1 && hit.col <= r.c2);
      if (!inside) {
        if (hit.area === 'colHeader') onSel(colsSel([hit.col]));
        else if (hit.area === 'rowHeader') onSel(rowsSel([hit.row]));
        else onSel(cellSel(hit.row, hit.col));
      }
      onContextMenu(e.clientX, e.clientY);
      return;
    }
    const ds = dragSourceAt(x, y, hit);
    if (ds) {
      drag.current = ds;
      e.preventDefault();
      return;
    }
    if (hit.area === 'corner') {
      onSel({ kind: 'cells', ranges: [{ r1: 0, c1: 0, r2: MAX_ROW, c2: MAX_COL }], active: { row: 0, col: 0 }, anchor: { row: 0, col: 0 } });
      return;
    }
    const kind = hit.area === 'colHeader' ? 'cols' : hit.area === 'rowHeader' ? 'rows' : 'cells';
    if (e.shiftKey) extend(hit, kind, true, true);
    else extend(hit, kind, e.ctrlKey, false);
    selecting.current = kind;
  };

  useEffect(() => {
    const move = (e: MouseEvent) => {
      const { x, y } = local(e);
      const d = drag.current;
      if (d) {
        if (!d.active && Math.hypot(x - d.startX, y - d.startY) > 4) d.active = true;
        if (d.active) updateDrop(d, x, y, { shift: e.shiftKey, ctrl: e.ctrlKey, alt: e.altKey });
        return;
      }
      if (selecting.current) {
        extend(hitTest(x, y), selecting.current, true, true);
        return;
      }
      // Курсор: «перемещение» над краем выделения и выделенными заголовками.
      const sc = scroller.current!;
      if (sc.contains(e.target as Node) && x < sc.clientWidth && y < sc.clientHeight) {
        const hit = hitTest(x, y);
        const edge = dragSourceAt(x, y, hit);
        sc.style.cursor = edge ? 'move' : hit.area === 'cell' ? 'cell' : 'default';
        // Карточка-подсказка зависит от того, что под указателем (см. tips.tsx).
        sc.dataset.tip = edge ? 'grid.edge' : `grid.${hit.area}`;
      }
    };
    const up = (e: MouseEvent) => {
      const d = drag.current;
      drag.current = null;
      selecting.current = null;
      if (d?.active && d.drop) {
        const { x, y } = local(e);
        updateDrop(d, x, y, { shift: e.shiftKey, ctrl: e.ctrlKey, alt: e.altKey });
        props.current.onHint('');
        props.current.onDrop(d.drop);
      }
      draw();
    };
    // Alt во время перетаскивания не должен открывать меню окна.
    const key = (e: KeyboardEvent) => {
      if (drag.current?.active && e.key === 'Alt') e.preventDefault();
      if (drag.current?.active && (e.key === 'Escape')) {
        drag.current = null;
        props.current.onHint('');
        draw();
      }
      if (drag.current?.active && ['Shift', 'Control', 'Alt'].includes(e.key)) {
        // Смена режима без движения мыши — подсказка обновляется сразу.
        const d = drag.current;
        if (d.drop) {
          d.drop = { ...d.drop, mods: { shift: e.shiftKey, ctrl: e.ctrlKey, alt: e.altKey } } as Drop;
          props.current.onHint(hint(d));
          draw();
        }
      }
    };
    window.addEventListener('mousemove', move);
    window.addEventListener('mouseup', up);
    window.addEventListener('keydown', key);
    window.addEventListener('keyup', key);
    return () => {
      window.removeEventListener('mousemove', move);
      window.removeEventListener('mouseup', up);
      window.removeEventListener('keydown', key);
      window.removeEventListener('keyup', key);
    };
  });

  // Canvas лежит под прокручиваемым слоем: прокрутка нативная, а рисуется только видимое.
  return (
    <div className="grid-wrap">
      <canvas ref={canvas} className="grid-canvas" />
      <div
        ref={scroller}
        className="grid-scroller"
        data-tip-follow=""
        tabIndex={0}
        onScroll={draw}
        onMouseDown={onMouseDown}
        onContextMenu={(e) => e.preventDefault()}
        data-testid="grid"
      >
        <div style={{ width: cols.total + headW, height: rows.total + headH }} />
      </div>
    </div>
  );
});
