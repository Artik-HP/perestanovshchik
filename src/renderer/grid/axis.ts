// Позиции строк или столбцов: префиксные суммы размеров, поиск индекса по координате двоичным поиском.

/** Ширина столбца Excel (в символах) → пиксели при масштабе 100 %. */
export const colWidthPx = (w: number) => Math.round(w * 7 + 5);
/** Высота строки (пункты) → пиксели. */
export const rowHeightPx = (h: number) => Math.round((h * 4) / 3);
export const DEFAULT_COL = 64;
export const DEFAULT_ROW = 20;

export class Axis {
  readonly prefix: Float64Array;

  constructor(
    readonly count: number,
    defaultSize: number,
    sizes: Map<number, number>,
    zoom: number,
  ) {
    this.prefix = new Float64Array(count + 1);
    for (let i = 0; i < count; i++) this.prefix[i + 1] = this.prefix[i] + (sizes.get(i) ?? defaultSize) * zoom;
  }

  get total(): number {
    return this.prefix[this.count];
  }

  pos(i: number): number {
    return this.prefix[Math.max(0, Math.min(i, this.count))];
  }

  size(i: number): number {
    return this.pos(i + 1) - this.pos(i);
  }

  /** Индекс элемента, в котором лежит координата px. */
  indexAt(px: number): number {
    if (px <= 0) return 0;
    let lo = 0;
    let hi = this.count - 1;
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1;
      if (this.prefix[mid] <= px) lo = mid;
      else hi = mid - 1;
    }
    return lo;
  }

  /** Ближайшая граница между элементами (0…count) — место вставки при перетаскивании. */
  boundaryAt(px: number): number {
    const i = this.indexAt(px);
    return px - this.pos(i) > this.size(i) / 2 ? i + 1 : i;
  }
}
