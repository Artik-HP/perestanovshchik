// Модель книги: содержимое — в HyperFormula, оформление — в SheetMeta.
// Все изменения идут через mutate()/metaW(), чтобы журнал транзакции мог их откатить.
import { HyperFormula, type RawCellContent, type CellValue } from 'hyperformula';
import { COL_LETTERS_RE, colToLetters, lettersToCol } from './address';
import { sortRowsInBulk } from './bulk-rows';
import { OpError } from './errors';
import { quoteSheetPrefixes } from './formula-refs';
import { speedUp } from './hf-speed';
import { q } from './i18n';
import { cloneMeta, emptyMeta, type SheetMeta } from './meta';

export interface SheetInput {
  name: string;
  cells: RawCellContent[][];
  meta?: Partial<SheetMeta>;
}

/** Журнал транзакции: сколько действий HF откатить и какие метаданные вернуть. */
export interface Journal {
  hfCount: number;
  /** Обменный снимок: undefined — листа не было. При откате/повторе содержимое меняется местами. */
  metaSwap: Map<number, SheetMeta | undefined>;
  orderSwap: number[];
}

export const HF_CONFIG = {
  licenseKey: 'gpl-v3',
  undoLimit: Infinity,
  // useColumnIndex не включаем: в HF 3.5 отмена moveColumns в пакете с ним падает.
  useColumnIndex: false,
  // Даты хранятся числами, как в Excel; формат даты лежит в стиле ячейки.
  dateFormats: ['DD.MM.YYYY'],
  decimalSeparator: '.' as const,
  thousandSeparator: '' as const,
  // Пределы листа как в Excel (по умолчанию в HF — 40 000 строк и 18 278 столбцов).
  maxRows: 1_048_576,
  maxColumns: 16_384,
};

/** С какого числа строк сортировка записывается одним куском (bulk-rows.ts). */
const MANY_ROWS = 1000;

export class Workbook {
  readonly hf: HyperFormula;
  /** Порядок вкладок: id листов HyperFormula. */
  order: number[] = [];
  meta = new Map<number, SheetMeta>();
  private tx: Journal | null = null;
  /** Размеры листов до первого изменения; любое изменение, отмена и повтор их сбрасывают. */
  private sizes = new Map<number, { rows: number; cols: number }>();

  private constructor(hf: HyperFormula) {
    this.hf = hf;
  }

  static create(sheets: SheetInput[]): Workbook {
    // buildFromSheets в 2–3 раза быстрее, чем addSheet + setSheetContent (нет поштучного учёта для отмены).
    // Порядок ключей объекта JavaScript может поменять (имена-числа вроде «2024» встают первыми),
    // но порядок листов хранится в wb.order, а id сопоставляются по имени.
    const input: Record<string, RawCellContent[][]> = Object.create(null);
    for (const s of sheets) input[s.name] = normalizeCells(s.cells);
    const hf = HyperFormula.buildFromSheets(input, HF_CONFIG);
    const wb = new Workbook(hf);
    for (const s of sheets) {
      const id = hf.getSheetId(s.name)!;
      wb.order.push(id);
      wb.meta.set(id, { ...emptyMeta(s.name), ...s.meta, name: s.name });
    }
    // Загрузка файла не должна попадать в историю отмены.
    hf.clearUndoStack();
    hf.clearRedoStack();
    speedUp(hf);
    return wb;
  }

  // ───────────── транзакции ─────────────

  beginTx(): void {
    this.tx = { hfCount: 0, metaSwap: new Map(), orderSwap: [...this.order] };
  }

  endTx(): Journal {
    const j = this.tx!;
    this.tx = null;
    return j;
  }

  get inTx(): boolean {
    return this.tx !== null;
  }

  /** Изменение содержимого HF одним пунктом отмены. */
  mutate(fn: () => void): void {
    if (!this.tx) throw new Error('internal: mutate outside transaction');
    // HF фиксирует пункт отмены даже при исключении внутри batch, поэтому считаем заранее.
    this.tx.hfCount++;
    this.sizes.clear();
    try {
      this.hf.batch(fn);
    } finally {
      this.sizes.clear();
    }
  }

  /** Метаданные листа для записи: при первом касании в транзакции делается снимок. */
  metaW(id: number): SheetMeta {
    if (!this.tx) throw new Error('internal: metaW outside transaction');
    if (!this.tx.metaSwap.has(id)) {
      const cur = this.meta.get(id);
      this.tx.metaSwap.set(id, cur && cloneMeta(cur));
    }
    return this.meta.get(id)!;
  }

  /** Откат или повтор журнала: метаданные и порядок листов меняются местами со снимком. */
  swapJournal(j: Journal): void {
    this.sizes.clear();
    for (const [id, saved] of j.metaSwap) {
      const live = this.meta.get(id);
      if (saved === undefined) this.meta.delete(id);
      else this.meta.set(id, saved);
      j.metaSwap.set(id, live);
    }
    const o = this.order;
    this.order = j.orderSwap;
    j.orderSwap = o;
  }

  addSheet(name: string): number {
    if (!this.tx) throw new Error('internal: addSheet outside transaction');
    let id = -1;
    this.mutate(() => {
      this.hf.addSheet(name);
      id = this.hf.getSheetId(name)!;
    });
    this.tx.metaSwap.set(id, undefined);
    this.meta.set(id, emptyMeta(name));
    this.order.push(id);
    return id;
  }

  // ───────────── чтение ─────────────

  sheetNames(): string[] {
    return this.order.map((id) => this.meta.get(id)!.name);
  }

  sheetId(name: string | undefined): number {
    if (name === undefined) return this.order[0];
    const id = this.hf.getSheetId(name);
    if (id === undefined || !this.meta.has(id)) {
      // Поиск без учёта регистра: «лист2» = «Лист2».
      const found = this.order.find((i) => this.meta.get(i)!.name.toLowerCase() === name.trim().toLowerCase());
      if (found === undefined) throw new OpError('sheetNotFound', { name });
      return found;
    }
    return id;
  }

  sheetName(id: number): string {
    return this.meta.get(id)!.name;
  }

  /**
   * Размер таблицы по последней непустой ячейке. HyperFormula расширяет лист до края любого диапазона
   * в формулах: из-за «=SUM(B2:B500)» концом таблицы на 20 строк считалась бы строка 500.
   */
  size(id: number): { rows: number; cols: number } {
    const hit = this.sizes.get(id);
    if (hit) return { ...hit };
    const { height, width } = this.hf.getSheetDimensions(id);
    const empty = (row: number, col: number) => this.hf.isCellEmpty({ sheet: id, row, col });
    let rows = height;
    let cols = width;
    const rowEmpty = (r: number) => {
      for (let c = 0; c < cols; c++) if (!empty(r, c)) return false;
      return true;
    };
    const colEmpty = (c: number) => {
      for (let r = 0; r < rows; r++) if (!empty(r, c)) return false;
      return true;
    };
    while (rows > 0 && rowEmpty(rows - 1)) rows--;
    while (cols > 0 && colEmpty(cols - 1)) cols--;
    if (!this.hf.isEvaluationSuspended()) this.sizes.set(id, { rows, cols });
    return { rows, cols };
  }

  /** Переставляет строки: newPos[прежний номер] = новый. HyperFormula ждёт номера и для пустого запаса под таблицей. */
  reorderRows(id: number, newPos: number[]): void {
    if (newPos.length > MANY_ROWS && sortRowsInBulk(this, id, newPos)) return;
    const { height } = this.hf.getSheetDimensions(id);
    const full = newPos.length < height ? [...newPos, ...Array.from({ length: height - newPos.length }, (_, i) => newPos.length + i)] : newPos;
    this.mutate(() => this.hf.setRowOrder(id, full));
  }

  value(id: number, row: number, col: number): CellValue {
    return this.hf.getCellValue({ sheet: id, row, col });
  }

  raw(id: number, row: number, col: number): RawCellContent {
    return this.hf.getCellSerialized({ sheet: id, row, col });
  }

  /** Заголовки — значения первой строки. */
  headers(id: number): string[] {
    const { cols } = this.size(id);
    const out: string[] = [];
    for (let c = 0; c < cols; c++) {
      const v = this.value(id, 0, c);
      out.push(v === null || v === undefined ? '' : String(v).trim());
    }
    return out;
  }

  /**
   * Есть ли строка заголовков: первая строка целиком текстовая и непустая хотя бы в одной ячейке.
   */
  hasHeader(id: number): boolean {
    const { cols, rows } = this.size(id);
    if (rows < 1) return false;
    let text = 0;
    for (let c = 0; c < cols; c++) {
      const v = this.value(id, 0, c);
      if (v === null) continue;
      if (typeof v !== 'string') return false;
      text++;
    }
    return text > 0;
  }

  /** Подпись столбца для отчётов: «Цена» или буква. */
  colLabel(id: number, col: number): string {
    const h = this.hasHeader(id) ? this.headers(id)[col] : '';
    return h ? q(h) : colToLetters(col);
  }

  /** Столбец по букве или названию заголовка. */
  resolveColumn(id: number, ref: string): number {
    return resolveColumnIn(this.hasHeader(id) ? this.headers(id) : [], ref);
  }
}

/** Столбец по букве или названию среди заголовков (headers пуст — заголовков нет). Общая часть для листов и внешних таблиц. */
export function resolveColumnIn(headers: string[], ref: string): number {
  const name = ref.trim();
  // «#C» — строго буква столбца (так ссылается интерфейс, чтобы не спутать с заголовком «C»).
  const strict = /^#([A-Za-z]{1,3})$/.exec(name);
  if (strict) return lettersToCol(strict[1]);
  
  const norm = (s: string) => s.toLowerCase().replace(/ё/g, 'е').replace(/\s+/g, ' ');  // i18n-ok: ё → е
  const hits: number[] = [];
  headers.forEach((h, i) => {
    if (h && norm(h) === norm(name)) hits.push(i);
  });
  if (hits.length === 1) return hits[0];
  if (hits.length > 1) {
    const options = hits.map((i) => ({ label: `${q(headers[i])} (${colToLetters(i)})`, value: colToLetters(i) }));
    throw new OpError('ambiguousColumn', { name, options: options.map((o) => o.label).join(', ') }, options);
  }
  if (COL_LETTERS_RE.test(name)) return lettersToCol(name);

  // Похожие: вхождение, опечатка или та же основа слова («Цену» → «Цена закупки», «Цена продажи»).
  const stem = norm(name).replace(/(ами|ями|ой|ей|ом|ем|ам|ям|ах|ях|ую|юю|а|я|у|ю|е|ы|и|о|ь)$/, ''); // i18n-ok: окончания
  const similar = headers
    .map((h, i) => ({ h, i }))
    .filter(
      ({ h }) =>
        h &&
        (norm(h).includes(norm(name)) ||
          norm(name).includes(norm(h)) ||
          levenshtein(norm(h), norm(name)) <= 2 ||
          (stem.length >= 3 && !/\s/.test(norm(name)) && norm(h).startsWith(stem))),
    );
  if (similar.length > 0) {
    const options = similar.map(({ h, i }) => ({ label: `${q(h)} (${colToLetters(i)})`, value: colToLetters(i) }));
    throw new OpError('columnNotFoundSimilar', { name, suggestions: options.map((o) => o.label).join(', ') }, options);
  }
  throw new OpError('columnNotFound', { name });
}

/** Формулы из файла приводятся к виду, понятному HyperFormula. */
function normalizeCells(cells: RawCellContent[][]): RawCellContent[][] {
  return cells.map((row) => {
    let changed: RawCellContent[] | undefined;
    for (let col = 0; col < row.length; col++) {
      const value = row[col];
      if (typeof value !== 'string' || value[0] !== '=' || !value.includes('!')) continue;
      const normalized = quoteSheetPrefixes(value);
      if (value === normalized) continue;
      changed ??= row.slice();
      changed[col] = normalized;
    }
    return changed ?? row;
  });
}

export function isEmptyContent(v: RawCellContent | CellValue): boolean {
  return v === null || v === undefined || v === '';
}

function levenshtein(a: string, b: string): number {
  const dp = Array.from({ length: b.length + 1 }, (_, i) => i);
  for (let i = 1; i <= a.length; i++) {
    let prev = dp[0];
    dp[0] = i;
    for (let j = 1; j <= b.length; j++) {
      const tmp = dp[j];
      dp[j] = Math.min(dp[j] + 1, dp[j - 1] + 1, prev + (a[i - 1] === b[j - 1] ? 0 : 1));
      prev = tmp;
    }
  }
  return dp[b.length];
}
