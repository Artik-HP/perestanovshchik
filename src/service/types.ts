// Типы обмена между интерфейсом и процессом ядра. Только данные — без классов.
import type { Rect } from '../core/address';
import type { Choice } from '../core/errors';
import type { MergePolicy } from '../core/ops/types';
import type { AiBookContext } from '../core/ai-context';
import type { ColumnSpec, KeyColumns, SelectiveKeyOptions } from '../core/key-schema';

export type { Rect, Choice, MergePolicy, AiBookContext };

/** Операция каталога в виде инструмента для ИИ (формат tools OpenRouter/OpenAI). */
export interface ToolDefinition {
  type: 'function';
  function: { name: string; description: string; parameters: Record<string, unknown> };
}

export interface SheetInfo {
  id: number;
  name: string;
  rows: number;
  cols: number;
}

export interface DocInfo {
  docId: string;
  name: string;
  path: string;
  sheets: SheetInfo[];
  /** Что может потеряться при сохранении. */
  losses: string[];
  /** Пометки при открытии (кодировка CSV и т. п.). */
  notes: string[];
  dirty: boolean;
  canUndo: boolean;
  canRedo: boolean;
  version: number;
}

export interface StyleView {
  b?: boolean;
  i?: boolean;
  u?: boolean;
  s?: boolean;
  size?: number;
  color?: string;
  bg?: string;
  h?: 'left' | 'center' | 'right';
  v?: 'top' | 'middle' | 'bottom';
  wrap?: boolean;
  /** Цвета рамок: сверху, справа, снизу, слева (пусто — нет рамки). */
  border?: [string?, string?, string?, string?];
}

/** [строка, столбец, текст, индекс стиля (-1 — нет), выравнивание вправо по умолчанию (число)] */
export type CellView = [number, number, string, number, boolean];

export interface Viewport {
  cells: CellView[];
  styles: StyleView[];
  /** Ячейки с примечаниями — красный уголок. */
  notes: [number, number][];
}

export interface SheetLayout {
  rows: number;
  cols: number;
  /** Ширина в единицах Excel (символы). */
  colWidths: [number, number][];
  /** Высота в пунктах. */
  rowHeights: [number, number][];
  merges: Rect[];
  frozen?: { rows: number; cols: number };
  hasHeader: boolean;
  headers: string[];
}

export interface CellInfo {
  address: string;
  /** Формула по-русски или отображаемое значение. */
  text: string;
  isFormula: boolean;
}

export interface Stats {
  cells: number;
  rows: number;
  cols: number;
  /** Отформатированные сумма и среднее, если в выделении есть числа. */
  sum?: string;
  avg?: string;
  count: number;
}

export interface OpCallDTO {
  op: string;
  params: unknown;
}

export interface ReportDTO {
  label: string;
  steps: string[];
  overwritten: number;
  notes: string[];
  calls: OpCallDTO[];
  /** Вызовы в виде для рецепта (столбцы — названиями). */
  recipe: OpCallDTO[];
  time: string;
}

export interface ErrorDTO {
  message: string;
  code?: string;
  options?: Choice[];
  /** Параметры ошибки: например, name — неоднозначное название столбца. */
  params?: Record<string, string | number>;
}

/** Итог проверки плана ИИ: шаги по-русски или ошибка с номером шага (с нуля). */
export type CheckResult = { ok: true; steps: string[] } | { ok: false; index: number; error: ErrorDTO };

export type ExecResult =
  | { ok: true; report: ReportDTO; doc: DocInfo }
  | { ok: false; error: ErrorDTO }
  /** Ручное действие затрёт непустые ячейки — нужно подтверждение; ничего не применено. */
  | { ok: false; confirm: { overwritten: number } };

export interface ExecOptions {
  label: string;
  calls: OpCallDTO[];
  mergePolicy: MergePolicy;
  /** Для ручных действий: спросить, если будут затёрты непустые ячейки. */
  askOverwrite: boolean;
}

/** Откуда переносится: строки, столбцы, диапазон или целый лист (индексы — с нуля). */
export interface TransferFrom {
  docId: string;
  sheet: number;
  kind: 'rows' | 'cols' | 'range' | 'sheet';
  rows?: number[];
  cols?: number[];
  rect?: Rect;
}

/** Куда: вставить строки/столбцы перед row/col, заменить ячейки с (row, col) или новым листом. */
export interface TransferTo {
  docId: string;
  sheet?: number;
  mode: 'insertRows' | 'insertCols' | 'cells' | 'newSheet';
  row?: number;
  col?: number;
}

export interface TransferOptions {
  from: TransferFrom;
  to: TransferTo;
  /** Копировать, а не переносить: источник не меняется. */
  copy?: boolean;
  label: string;
  askOverwrite: boolean;
}

export type TransferResult =
  | { ok: true; report: ReportDTO; docs: DocInfo[] }
  | { ok: false; error: ErrorDTO }
  | { ok: false; confirm: { overwritten: number } };

/** Перенос значений по ключу (артикулу) между листами и файлами: «из Т1 в Т9 — туда, где пусто». */
export interface KeyTransferOptions extends SelectiveKeyOptions {
  requestId?: string;
  from: { docId: string; sheet: number };
  to: { docId: string; sheet: number };
  /** Столбец-ключ в получателе (название или буква); не указан — определяется по данным. */
  key?: KeyColumns;
  /** Столбец-ключ в источнике, если называется иначе. */
  fromKey?: KeyColumns;
  /** Что переносить; не указано — все столбцы с совпадающими названиями. */
  columns?: ColumnSpec[];
  fill: import('../core/key-schema').KeyFill;
  /** Добавить в конец получателя строки, которых там нет. */
  addMissing: boolean;
  skipDuplicates?: boolean;
  /** После переноса очистить перенесённое в источнике. */
  move: boolean;
  label: string;
  askOverwrite?: boolean;
  reportFilter?: ReportFilter;
  /** Состояние двух файлов на момент подтверждаемого предпросмотра. */
  expectedVersions?: { from: number; to: number };
}

/** Что произойдёт при переносе по ключу — для окна перед выполнением; ничего не меняет. */
export type ReportFilter = 'all' | 'success' | 'skipped' | 'conflict' | 'missing' | 'different' | 'price' | 'quantity' | 'same' | 'protected' | 'duplicate' | 'blank' | 'matched';
export interface ReviewLine { key: string; product: string; result: string; differences: string; details: string }
export interface KeyPreview {
  review: ReviewLine[];
  reviewCount: number;
  /** Сколько значений будет записано и в скольких строках. */
  count: number;
  rows: number;
  /** Занятых ячеек получателя не тронуто / будет заменено. */
  busy: number;
  replaced: number;
  /** Сколько строк будет добавлено. */
  added: number;
  /** Ключи источника, которых нет в получателе (первые 20) и сколько их всего. */
  missing: string[];
  missingTotal: number;
  /** Пары столбцов: из какого в какой. */
  pairs: { from: string; to: string }[];
  keyFrom: string;
  keyTo: string;
  sourceKeyColumns: number[];
  targetKeyColumns: number[];
  matched: number;
  blankKeys: number;
  duplicatesFrom: number;
  duplicatesTo: number;
  skippedDuplicates: number;
  mergedTargets: number;
  filteredRows: number;
  existingRows: number;
  protectedFormulas: number;
  skippedComparison: number;
  versions: { from: number; to: number };
  missingFormulas: boolean;
  examples: { from: string; to: string; before: string; after: string }[];
}
export type KeyPreviewResult = { ok: true; preview: KeyPreview } | { ok: false; error: ErrorDTO };

export interface ConditionToNewFile {
  docId: string;
  sheet: number;
  conditions: { column: string; op: import('../shared/conditions').CondOp; value?: string | number }[];
  join: 'and' | 'or';
  label: string;
}

/** Отмена или повтор: состояние файла и — если действие было связано с другим файлом — его тоже. */
export type UndoResult = DocInfo & { linked?: DocInfo };

export interface RecipeStepDTO {
  op: string;
  params: unknown;
  description: string;
}

export interface RecipeDTO {
  name: string;
  created: string;
  steps: RecipeStepDTO[];
}

export interface CommandOptions {
  requestId?: string;
  /** Лист, на котором стоит пользователь. */
  sheet: number;
  text: string;
  /** «Показывать план перед выполнением»: вернуть шаги, ничего не меняя. */
  plan?: boolean;
  /** Выделение (с нуля) — для «выделенное», «выделенные строки/столбцы». */
  selection?: { r1: number; c1: number; r2: number; c2: number };
}

/** Кем распознана команда: встроенный разборщик, рецепт или ИИ. */
/** phrase — команда выполнена по словам, которым пользователь научил программу. */
export type CommandBy = 'builtin' | 'recipe' | 'phrase' | 'ai';

/** Для журнала: какая модель ответила и сколько стоила команда (если OpenRouter вернул). */
export interface AiUsage {
  model: string;
  cost?: number;
}

export type CommandResult =
  | { ok: false; kind: 'workshop'; action: 'reconcile' | 'lastReport' | 'transferByKey' | 'selective'; from?: KeyTransferOptions['from']; to?: KeyTransferOptions['to']; filter?: ReportFilter; preset?: Partial<KeyTransferOptions> }
  | { ok: true; report: ReportDTO; doc: DocInfo; /** Другие файлы, которые тоже изменились (перенос между файлами). */ docs?: DocInfo[]; by: CommandBy; ai?: AiUsage }
  /** Встроенный разборщик не понял команду. */
  | { ok: false; kind: 'unknown'; message: string; example: string; /** Команда после подстановки своих слов — её и получит ИИ. */ text?: string }
  /** Программа ответила, таблицу не меняла: «запомнила вашу команду». */
  | { ok: false; kind: 'info'; message: string }
  /** Команда самой программе («отмени», «сохрани»): окно выполняет пункт меню cmd. */
  | { ok: false; kind: 'ui'; cmd: string }
  /** calls — что пытались выполнить: после ответа на уточняющий вопрос их выполняют заново. */
  | { ok: false; kind: 'error'; error: ErrorDTO; calls?: OpCallDTO[]; ai?: AiUsage }
  /** transfer — перенос между файлами: его выполняют окном переноса, а не списком вызовов (calls пуст). */
  | { ok: false; kind: 'plan'; steps: string[]; calls: OpCallDTO[]; by: CommandBy; ai?: AiUsage; transfer?: KeyTransferOptions }
  /** ИИ не помог: нет сети, ключа, денег, модель не справилась… Ничего не изменено. */
  /** reply — слова модели: её вопрос вместе с ответом пользователя уйдёт в следующий запрос. */
  | { ok: false; kind: 'ai'; message: string; code?: string; reply?: string; ai?: AiUsage };

/** Своя фраза: команда целиком или слово-замена; steps — выученные у ИИ готовые шаги. */
export interface PhraseDTO {
  phrase: string;
  kind: 'command' | 'word';
  command: string;
  steps?: RecipeStepDTO[];
  created: string;
}

export interface HistoryItem {
  label: string;
  steps: string[];
  time: string;
}

export interface RecoveryItem {
  id: string;
  name: string;
  path: string;
  time: string;
}

/** Методы процесса ядра. Имена совпадают с методами CoreService. */
export interface CoreApi {
  open(path: string): Promise<DocInfo>;
  close(docId: string): Promise<void>;
  doc(docId: string): Promise<DocInfo>;
  layout(docId: string, sheet: number): Promise<SheetLayout>;
  viewport(docId: string, sheet: number, rect: Rect): Promise<Viewport>;
  cellInfo(docId: string, sheet: number, row: number, col: number): Promise<CellInfo>;
  stats(docId: string, sheet: number, rects: Rect[]): Promise<Stats>;
  execute(docId: string, opts: ExecOptions): Promise<ExecResult>;
  undo(docId: string): Promise<UndoResult>;
  redo(docId: string): Promise<UndoResult>;
  undoTo(docId: string, index: number): Promise<UndoResult>;
  /** Перенос или копирование между файлами («Два файла рядом») и между листами одного файла. */
  transfer(opts: TransferOptions): Promise<TransferResult>;
  /** Перенос значений по ключу (артикулу) между листами и файлами. */
  keyTransfer(opts: KeyTransferOptions): Promise<TransferResult>;
  /** Предпросмотр переноса по ключу: что будет перенесено, пропущено и не найдено. */
  keyPreview(opts: KeyTransferOptions): Promise<KeyPreviewResult>;
  exportKeyReport(opts: KeyTransferOptions | null, path: string, filter?: ReportFilter): Promise<void>;
  /** «Переместить по условию» → «В новый файл»: создаёт файл и переносит в него строки. */
  conditionToNewFile(opts: ConditionToNewFile): Promise<TransferResult>;
  /** Команда обычными словами — встроенный разборщик (ИИ — этап 5). */
  command(docId: string, opts: CommandOptions): Promise<CommandResult>;
  /** Подсказки для строки команд: заголовки текущего листа и имена листов. */
  completions(docId: string, sheet: number): Promise<{ columns: string[]; sheets: string[]; recipes: string[]; phrases: string[] }>;
  /** Свои слова и команды. */
  listPhrases(): Promise<PhraseDTO[]>;
  /** Сохраняет фразу (oldPhrase — прежнее написание при изменении). */
  savePhrase(phrase: Omit<PhraseDTO, 'created'> & { created?: string }, oldPhrase?: string): Promise<PhraseDTO[]>;
  deletePhrase(phrase: string): Promise<PhraseDTO[]>;
  listRecipes(): Promise<RecipeDTO[]>;
  /** Сохраняет рецепт (с тем же именем — заменяет). */
  saveRecipe(recipe: RecipeDTO, oldName?: string): Promise<RecipeDTO[]>;
  deleteRecipe(name: string): Promise<RecipeDTO[]>;
  /** Для ИИ (вызывает главный процесс). */
  aiContext(docId: string, sheet: number, selection: { r1: number; c1: number; r2: number; c2: number } | undefined, sampleRows: number): Promise<AiBookContext>;
  aiTools(): Promise<ToolDefinition[]>;
  /** sheet — текущий лист окна: от него отсчитывается «куда» в переносе между файлами от ИИ. */
  checkCalls(docId: string, calls: OpCallDTO[], sheet?: number): Promise<CheckResult>;
  /** Значения условий из плана ИИ → как они написаны в таблице («отгруженные» → «Отгружен»). */
  matchValues(docId: string, calls: OpCallDTO[], sheet: number): Promise<OpCallDTO[]>;
  /** Перенос значений между файлами по плану ИИ: выполняет или (plan) только описывает. */
  aiTransfer(docId: string, sheet: number, params: unknown, label: string, plan?: boolean): Promise<CommandResult>;
  runRecipe(docId: string, sheet: number, name: string): Promise<CommandResult>;
  exportRecipes(path: string, names: string[]): Promise<void>;
  /** Добавляет рецепты из файла; совпадающие имена получают «(2)». Возвращает число добавленных. */
  importRecipes(path: string): Promise<{ added: number; recipes: RecipeDTO[] }>;
  /** Добавить недостающие рецепты-образцы. */
  /** Без names — основной набор; с names — выбранные рецепты из каталога образцов. */
  addPresetRecipes(names?: string[]): Promise<{ added: number; recipes: RecipeDTO[] }>;
  history(docId: string): Promise<{ items: HistoryItem[]; undone: number }>;
  suggestSavePath(docId: string): Promise<string>;
  save(docId: string, path: string): Promise<DocInfo>;
  checkpoint(): Promise<number>;
  recoveryList(): Promise<RecoveryItem[]>;
  restoreRecovery(id: string): Promise<DocInfo>;
}
