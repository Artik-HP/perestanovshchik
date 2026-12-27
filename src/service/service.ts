// Сервис ядра: открытые документы, выдача видимой части листа, выполнение операций, сохранение.
// Работает в отдельном процессе (utilityProcess), чтобы тяжёлые вычисления не блокировали интерфейс.
import { protectText } from '../core/text';
import { zStock } from '../core/stock-schema';
import { randomUUID } from 'node:crypto';
import { copyFile, mkdir, readFile, stat } from 'node:fs/promises';
import { homedir } from 'node:os';
import { basename, dirname, extname, join, resolve } from 'node:path';
import { cellKey, colToLetters, type Rect } from '../core/address';
import { OpError } from '../core/errors';
import { formatNumber, formatValue, formulaToRu } from '../core/format';
import { History, OverwriteRequired, TransactionError, type HistoryEntry, type OpCall, type Report } from '../core/history';
import { buildAiContext, type AiBookContext } from '../core/ai-context';
import { matchedRows } from '../core/ops/condition';
import { movedKeyCells, planKeyTransfer, readSourceTable, type Reconciliation, type KeyOptions } from '../core/ops/keys';
import { reconciliationXlsx, reviewLine, selected, type ReportInput } from '../core/io/reconciliation';
import { OPERATIONS, publicOp, toolDefinitions } from '../core/ops/registry';
import { buildClip, countDependents, freeSheetName } from '../core/transfer';
import { closestExample, parseCommand, parseLocal, type ParseDoc } from '../core/commands';
import { findMissingPlace, resolvePlace, type ParsedTransfer } from '../core/free-transfer';
import { TRANSFER_TOOL, transferToolDefinition, zAiTransfer, type AiTransferParams } from '../core/ai-transfer';
import { norm } from '../core/words';
import { findValue, hasText, matchValues } from '../core/table-words';
import { allExamples } from '../core/command-help';
import { checkPhrase, expandPhrases, samePhrase, teaching, zPhrase, type Expanded, type Phrase } from '../core/phrases';
import { uiCommand } from '../core/ui-words';
import { catalogRecipes, presetRecipes } from '../core/recipe-presets';
import { recipeCalls, zRecipe, type Recipe } from '../core/recipes';
import { q, t } from '../core/i18n';
import { readTable, type OpenedBook } from '../core/io/open';
import { writeXlsx } from '../core/io/xlsx';
import { stripTableExt } from '../shared/formats';
import { Workbook } from '../core/workbook';
import { writeAtomic } from './files';
import { captureWorkbook, RecoveryStore, restoreWorkbook } from './recovery';
import type {
  CellInfo,
  CoreApi,
  DocInfo,
  ErrorDTO,
  ExecOptions,
  ExecResult,
  HistoryItem,
  ReportDTO,
  SheetLayout,
  Stats,
  StyleView,
  ConditionToNewFile,
  ReportFilter,
  KeyPreviewResult,
  KeyTransferOptions,
  CommandOptions,
  CommandResult,
  OpCallDTO,
  PhraseDTO,
  RecipeDTO,
  TransferOptions,
  TransferResult,
  UndoResult,
  Viewport,
  CheckResult,
  ToolDefinition,
} from './types';

interface Doc {
  id: string;
  path: string;
  name: string;
  wb: Workbook;
  h: History;
  losses: string[];
  notes: string[];
  version: number;
  /** Точный пункт истории. null — исходное состояние, undefined — книга ещё не сохранена. */
  savedPath?: string;
  savedAt: HistoryEntry | null | undefined;
  recovery?: { id: string; revision?: HistoryEntry | null };
}

function once<T>(f: (word: string) => T): (word: string) => T {
  const seen = new Map<string, T>();
  return (word) => {
    if (!seen.has(word)) seen.set(word, f(word));
    return seen.get(word)!;
  };
}

export class CoreService implements CoreApi {
  private docs = new Map<string, Doc>();
  private seq = 0;
  private newSeq = 0;
  /**
   * Перенос между файлами — две записи истории (вставка в получателе, изъятие в источнике).
   * Каждая знает о второй, чтобы Ctrl+Z в любом из файлов отменял обе.
   */
  private links = new WeakMap<HistoryEntry, { docId: string; docName: string; entry: HistoryEntry }>();

  private completed = new Set<string>();
  private lastTransfer?: { sourceEntry:HistoryEntry|null; options: KeyTransferOptions; report: ReportInput; entry: HistoryEntry };
  private recipes: Recipe[] | null = null;
  private phrases: Phrase[] | null = null;
  private phraseQueue: Promise<unknown> = Promise.resolve();
  private recipeQueue: Promise<unknown> = Promise.resolve();
  private fileQueue: Promise<unknown> = Promise.resolve();
  private readonly recovery: RecoveryStore;

  /** recipesFile — где хранятся рецепты (по умолчанию рядом с папкой резервных копий). */
  constructor(
    private readonly backupDir: string,
    private readonly recipesFile = join(dirname(backupDir), 'recipes.json'),
    /** Первый запуск (файла рецептов ещё нет) — положить рецепты-образцы. */
    private readonly seedPresets = false,
    /** Свои слова и команды — рядом с рецептами. */
    private readonly phrasesFile = join(dirname(recipesFile), 'phrases.json'),
  ) {
    this.recovery = new RecoveryStore(join(dirname(backupDir), 'recovery'));
  }

  private get(docId: string): Doc {
    const d = this.docs.get(docId);
    if (!d) throw new OpError('docNotFound');
    return d;
  }

  private info(d: Doc): DocInfo {
    return {
      docId: d.id,
      name: d.name,
      path: d.path,
      sheets: d.wb.order.map((id) => ({ id, name: d.wb.sheetName(id), ...d.wb.size(id) })),
      losses: d.losses,
      notes: d.notes,
      dirty: this.revision(d) !== d.savedAt,
      canUndo: d.h.canUndo,
      canRedo: d.h.canRedo,
      version: d.version,
    };
  }

  private revision(d: Doc): HistoryEntry | null {
    return d.h.entries.at(-1) ?? null;
  }

  private queueFile<T>(op: () => Promise<T>): Promise<T> {
    const result = this.fileQueue.then(op);
    this.fileQueue = result.catch(() => undefined);
    return result;
  }

  async open(path: string): Promise<DocInfo> {
    const ext = extname(path).toLowerCase();
    let bytes: Uint8Array;
    try {
      bytes = await readFile(path);
    } catch (e) {
      throw new OpError('fileRead', { details: (e as Error).message });
    }
    let book: OpenedBook;
    try {
      book = await readTable(bytes, basename(path, extname(path)), ext);
    } catch (e) {
      if (e instanceof OpError) throw e;
      throw new OpError('fileRead', { details: (e as Error).message });
    }
    const { wb, losses, notes } = book;
    const id = `doc${++this.seq}`;
    const doc: Doc = { id, path, name: basename(path), wb, h: new History(wb), losses, notes, version: 1, savedAt: null };
    this.docs.set(id, doc);
    return this.info(doc);
  }

  async close(docId: string): Promise<void> {
    return this.queueFile(async () => {
      const d = this.docs.get(docId);
      if (d) await this.clearRecovery(d);
      if (this.lastTransfer?.options.to.docId === docId) this.lastTransfer = undefined;
      this.docs.delete(docId);
    });
  }

  async checkpoint(): Promise<number> {
    return this.queueFile(async () => {
      let written = 0;
      for (const d of this.docs.values()) {
        const revision = this.revision(d);
        if (revision === d.savedAt) {
          await this.clearRecovery(d);
          continue;
        }
        if (d.recovery && revision === d.recovery.revision) continue;
        const id = d.recovery?.id ?? randomUUID();
        try {
          const data = captureWorkbook(d.wb);
          await this.recovery.put(id, { name: d.name, path: d.path, losses: d.losses }, data);
          d.recovery = { id, revision };
          written++;
        } catch (e) {
          console.warn('recovery:', e instanceof Error ? e.message : String(e));
        }
      }
      return written;
    });
  }

  async recoveryList() {
    return this.queueFile(async () => {
      const open = new Set([...this.docs.values()].map((d) => d.recovery?.id));
      return (await this.recovery.list()).filter((r) => !open.has(r.id));
    });
  }

  async restoreRecovery(recoveryId: string): Promise<DocInfo> {
    return this.queueFile(async () => {
      const existing = [...this.docs.values()].find((d) => d.recovery?.id === recoveryId);
      if (existing) return this.info(existing);
      try {
        const { meta, data } = await this.recovery.read(recoveryId);
        const wb = restoreWorkbook(data);
        const id = `doc${++this.seq}`;
        const d: Doc = {
          id, ...meta, wb, h: new History(wb), notes: [], version: 1,
          savedAt: undefined, recovery: { id: recoveryId, revision: null },
        };
        this.docs.set(id, d);
        return this.info(d);
      } catch (e) {
        throw new OpError('fileRead', { details: (e as Error).message });
      }
    });
  }

  private async clearRecovery(d: Doc): Promise<void> {
    if (!d.recovery) return;
    try {
      await this.recovery.remove(d.recovery.id);
      delete d.recovery;
    } catch (e) {
      // Ошибка уборки копии не превращает успешное сохранение в ошибку.
      console.warn('recovery:', e instanceof Error ? e.message : String(e));
    }
  }

  async doc(docId: string): Promise<DocInfo> {
    return this.info(this.get(docId));
  }

  async layout(docId: string, sheet: number): Promise<SheetLayout> {
    const { wb } = this.get(docId);
    const m = wb.meta.get(sheet)!;
    const hasHeader = wb.hasHeader(sheet);
    return {
      ...wb.size(sheet),
      colWidths: [...m.colWidths],
      rowHeights: [...m.rowHeights],
      merges: m.merges,
      frozen: m.frozen,
      hasHeader,
      headers: hasHeader ? wb.headers(sheet) : [],
    };
  }

  async viewport(docId: string, sheet: number, rect: Rect): Promise<Viewport> {
    const { wb } = this.get(docId);
    const { rows, cols } = wb.size(sheet);
    const meta = wb.meta.get(sheet)!;
    const styles: StyleView[] = [];
    const styleIdx = new Map<string, number>();
    const out: Viewport = { cells: [], styles, notes: [] };
    const r2 = Math.min(rect.r2, rows - 1);
    const c2 = Math.min(rect.c2, cols - 1);
    // Стили и примечания могут быть и у пустых ячеек — берём их из метаданных.
    for (let r = rect.r1; r <= Math.max(r2, rect.r2); r++) {
      for (let c = rect.c1; c <= Math.max(c2, rect.c2); c++) {
        const cm = meta.cells.get(cellKey(r, c));
        const v = r <= r2 && c <= c2 ? wb.value(sheet, r, c) : null;
        if (v === null && !cm) continue;
        let si = -1;
        const sv = cm?.style ? styleView(cm.style) : null;
        if (sv) {
          const key = JSON.stringify(sv);
          si = styleIdx.get(key) ?? -1;
          if (si === -1) {
            si = styles.push(sv) - 1;
            styleIdx.set(key, si);
          }
        }
        const numFmt = cm?.style?.numFmt as string | undefined;
        out.cells.push([r, c, formatValue(v, numFmt), si, typeof v === 'number']);
        if (cm?.note) out.notes.push([r, c]);
      }
      // Пустая строка без метаданных за пределами данных — дальше ничего нет.
      if (r > r2 && meta.cells.size === 0) break;
    }
    return out;
  }

  async cellInfo(docId: string, sheet: number, row: number, col: number): Promise<CellInfo> {
    const { wb } = this.get(docId);
    const address = `${colToLetters(col)}${row + 1}`;
    const raw = wb.raw(sheet, row, col);
    if (typeof raw === 'string' && raw.startsWith('=')) return { address, text: formulaToRu(raw), isFormula: true };
    const numFmt = wb.meta.get(sheet)!.cells.get(cellKey(row, col))?.style?.numFmt as string | undefined;
    return { address, text: formatValue(wb.value(sheet, row, col), numFmt), isFormula: false };
  }

  async stats(docId: string, sheet: number, rects: Rect[]): Promise<Stats> {
    const { wb } = this.get(docId);
    const { rows, cols } = wb.size(sheet);
    let sum = 0;
    let numbers = 0;
    let count = 0;
    let cells = 0;
    const rowSet = new Set<number>();
    const colSet = new Set<number>();
    const seen = new Set<string>();
    for (const r of rects) {
      for (let i = r.r1; i <= r.r2 && i < Math.max(rows, r.r1 + 1); i++) rowSet.add(i);
      for (let j = r.c1; j <= r.c2 && j < Math.max(cols, r.c1 + 1); j++) colSet.add(j);
      cells += (r.r2 - r.r1 + 1) * (r.c2 - r.c1 + 1);
      for (let i = r.r1; i <= Math.min(r.r2, rows - 1); i++) {
        for (let j = r.c1; j <= Math.min(r.c2, cols - 1); j++) {
          const k = `${i}:${j}`;
          if (seen.has(k)) continue;
          seen.add(k);
          const v = wb.value(sheet, i, j);
          if (v === null || v === '') continue;
          count++;
          if (typeof v === 'number') {
            sum += v;
            numbers++;
          }
        }
      }
    }
    const res: Stats = { cells, rows: rowSet.size, cols: colSet.size, count };
    if (numbers > 0) {
      res.sum = formatNumber(sum);
      res.avg = formatNumber(sum / numbers);
    }
    return res;
  }

  async execute(docId: string, o: ExecOptions): Promise<ExecResult> {
    const d = this.get(docId);
    try {
      for (const call of o.calls) publicOp(call.op);
      if (o.calls.length===1 && o.calls[0].op==='transferByKey'){
        const p=publicOp('transferByKey').schema.parse(o.calls[0].params) as Omit<KeyTransferOptions,'from'|'to'> & {sheet?:string;from:string};
        const r=this.doKeyTransfer({...p,label:o.label,askOverwrite:o.askOverwrite,from:{docId,sheet:d.wb.sheetId(p.from)},to:{docId,sheet:d.wb.sheetId(p.sheet)}});
        return r.ok?{ok:true,report:r.report,doc:this.info(d)}:r;
      }
      const r = d.h.execute(o.label, o.calls, { mergePolicy: o.mergePolicy }, o.askOverwrite);
      d.version++;
      return { ok: true, report: reportDTO(r), doc: this.info(d) };
    } catch (e) {
      if (e instanceof OverwriteRequired) return { ok: false, confirm: { overwritten: e.overwritten } };
      return { ok: false, error: errorDTO(e) };
    }
  }

  async undo(docId: string): Promise<UndoResult> {
    const d = this.get(docId);
    const linked = this.step(d, 'undo');
    return { ...this.info(d), linked: linked && this.info(linked) };
  }

  async redo(docId: string): Promise<UndoResult> {
    const d = this.get(docId);
    const linked = this.step(d, 'redo');
    return { ...this.info(d), linked: linked && this.info(linked) };
  }

  async undoTo(docId: string, index: number): Promise<UndoResult> {
    const d = this.get(docId);
    if (!Number.isInteger(index) || index < -1) return this.info(d);
    let linked: Doc | undefined;
    while (d.h.entries.length > index + 1) linked = this.step(d, 'undo') ?? linked;
    while (d.h.entries.length < index + 1 && d.h.canRedo) linked = this.step(d, 'redo') ?? linked;
    return { ...this.info(d), linked: linked && this.info(linked) };
  }

  /** Шаг отмены/повтора с учётом связанной записи в другом файле. Возвращает этот другой файл. */
  private step(d: Doc, dir: 'undo' | 'redo'): Doc | undefined {
    const entry = dir === 'undo' ? d.h.entries.at(-1) : d.h.undoneEntries[0];
    if (!entry) return undefined;
    const link = this.links.get(entry);
    const other = link && this.docs.get(link.docId);
    if (link) {
      if (!other) throw new OpError('linkedClosed', { name: link.docName });
      const top = dir === 'undo' ? other.h.entries.at(-1) : other.h.undoneEntries[0];
      if (top !== link.entry) {
        // Связанная запись не «сверху»: в другом файле после неё были действия.
        const lost = dir === 'redo' && !other.h.undoneEntries.includes(link.entry);
        throw new OpError(lost ? 'linkedLost' : dir === 'undo' ? 'linkedUndo' : 'linkedRedo', { name: other.name });
      }
      other.h[dir]();
    }
    try { d.h[dir](); }
    catch (e) {
      if (other) other.h[dir==='undo'?'redo':'undo']();
      throw e;
    }
    if(other) other.version++;
    d.version++;
    return other;
  }

  // ───────────── перенос между файлами и листами ─────────────

  async transfer(o: TransferOptions): Promise<TransferResult> {
    try {
      return this.doTransfer(o);
    } catch (e) {
      if (e instanceof OverwriteRequired) return { ok: false, confirm: { overwritten: e.overwritten } };
      return { ok: false, error: errorDTO(e) };
    }
  }

  private doTransfer(o: TransferOptions): TransferResult {
    const src = this.get(o.from.docId);
    const dst = this.get(o.to.docId);
    const swb = src.wb;
    const sheet = o.from.sheet;
    if (!swb.meta.has(sheet)) throw new OpError('sheetNotFound', { name: String(sheet) });
    const size = swb.size(sheet);
    const range = (a: number, b: number) => Array.from({ length: Math.max(b - a + 1, 0) }, (_, i) => a + i);
    const { kind } = o.from;
    let rows: number[];
    let cols: number[];
    if (kind === 'rows') {
      rows = o.from.rows ?? [];
      cols = range(0, size.cols - 1);
    } else if (kind === 'cols') {
      rows = range(0, size.rows - 1);
      cols = o.from.cols ?? [];
    } else if (kind === 'range') {
      const r = o.from.rect!;
      rows = range(r.r1, r.r2);
      cols = range(r.c1, r.c2);
    } else {
      rows = range(0, size.rows - 1);
      cols = range(0, size.cols - 1);
    }
    if (kind !== 'sheet' && (rows.length === 0 || cols.length === 0)) throw new OpError('emptySheet', { name: swb.sheetName(sheet) });

    // Какая вставка подходит к чему.
    const mode = o.to.mode;
    const fits =
      (kind === 'rows' && (mode === 'insertRows' || mode === 'cells')) ||
      (kind === 'cols' && (mode === 'insertCols' || mode === 'cells')) ||
      (kind === 'range' && mode === 'cells') ||
      (kind === 'sheet' && mode === 'newSheet');
    if (!fits) {
      if (kind === 'range') throw new OpError('crossDocShift');
      throw new Error(`internal: transfer ${kind} → ${mode}`);
    }

    const same = src === dst;
    const dwb = dst.wb;
    const dSheet = mode === 'newSheet' ? undefined : (o.to.sheet ?? dwb.order[0]);
    if (dSheet !== undefined && !dwb.meta.has(dSheet)) throw new OpError('sheetNotFound', { name: String(dSheet) });
    if (same && dSheet === sheet) throw new Error('internal: transfer within one sheet — use moveRows/moveColumns/moveRange');
    const dSize = dSheet === undefined ? { rows: 0, cols: 0 } : dwb.size(dSheet);
    const row0 = mode === 'insertRows' ? Math.min(o.to.row ?? dSize.rows, dSize.rows) : mode === 'cells' ? (o.to.row ?? 0) : 0;
    const col0 = mode === 'insertCols' ? Math.min(o.to.col ?? dSize.cols, dSize.cols) : mode === 'cells' ? (o.to.col ?? 0) : 0;

    const clip = buildClip(swb, sheet, kind, rows, cols, row0, col0, same);
    const sheetName = swb.sheetName(sheet);
    const paste: OpCall = {
      op: 'pasteClip',
      params: {
        sheet: dSheet === undefined ? undefined : dwb.sheetName(dSheet),
        mode,
        row: row0,
        col: col0,
        clip,
        from: t('transfer.from', { doc: src.name, sheet: sheetName }),
      },
    };
    const cut: OpCall | null = o.copy
      ? null
      : {
          op: 'cutBlock',
          params: {
            sheet: sheetName,
            kind,
            rows: kind === 'cols' ? [] : rows,
            cols: kind === 'rows' ? [] : cols,
            to: dst.name,
            dependents: kind === 'sheet' ? 0 : countDependents(swb, sheet, rows, cols),
          },
        };
    const ctx = { mergePolicy: 'expand' as const };

    if (same) {
      // Внутри одного файла — одна транзакция и одна запись истории.
      const r = dst.h.execute(o.label, cut ? [paste, cut] : [paste], ctx, o.askOverwrite);
      dst.version++;
      return { ok: true, report: reportDTO(r), docs: [this.info(dst)] };
    }

    const rIn = dst.h.execute(o.label, [paste], ctx, o.askOverwrite);
    let rOut: Report | null = null;
    if (cut) {
      try {
        rOut = src.h.execute(o.label, [cut], ctx);
      } catch (e) {
        dst.h.discardLast();
        throw e;
      }
      const eIn = dst.h.entries.at(-1)!;
      const eOut = src.h.entries.at(-1)!;
      this.links.set(eIn, { docId: src.id, docName: src.name, entry: eOut });
      this.links.set(eOut, { docId: dst.id, docName: dst.name, entry: eIn });
      src.version++;
    }
    dst.version++;
    const report: Report = rOut
      ? { ...rIn, steps: [...rOut.steps, ...rIn.steps], notes: [...rOut.notes, ...rIn.notes] }
      : rIn;
    return { ok: true, report: reportDTO(report), docs: [this.info(dst), this.info(src)] };
  }

  // ───────────── перенос по ключу ─────────────

  private keyParts(o: KeyTransferOptions, audit?: Reconciliation) {
    const src = this.get(o.from.docId);
    const dst = this.get(o.to.docId);
    if (o.expectedVersions && (src.version !== o.expectedVersions.from || dst.version !== o.expectedVersions.to)) {
      throw new OpError('transferPlanChanged');
    }
    if (!src.wb.meta.has(o.from.sheet)) throw new OpError('sheetNotFound', { name: String(o.from.sheet) });
    if (!dst.wb.meta.has(o.to.sheet)) throw new OpError('sheetNotFound', { name: String(o.to.sheet) });
    if (src === dst && o.from.sheet === o.to.sheet) throw new OpError('keySameSheet');
    const sheetName = src.wb.sheetName(o.from.sheet);
    const label = src === dst ? q(sheetName) : t('transfer.from', { doc: src.name, sheet: sheetName });
    if (!['empty','all','emptyOrZero','higher','lower'].includes(o.fill)) throw new OpError('transferBadParams',{details:t('dlg.key.fill')});
    const stock = o.stock && zStock.parse(o.stock);
    if (stock && o.move) throw new OpError('stockFields');
    const table = readSourceTable(src.wb, o.from.sheet, label, !!stock, !!o.sourceFilter?.conditions.some(c=>c.op==='formula'));
    const opts: KeyOptions = {
      key: o.key, fromKey: o.fromKey, columns: o.columns, fill: o.fill, addMissing: o.addMissing, skipDuplicates: o.skipDuplicates,
      similarity:o.similarity, chosen:o.chosen, logic:o.logic, stock, targetFilter: o.targetFilter, sourceFilter: o.sourceFilter, onlyMissing: o.onlyMissing, keepFormulas: o.keepFormulas,
    };
    return { src, dst, table, opts, plan: planKeyTransfer(dst.wb, o.to.sheet, table, opts, audit) };
  }

  private snapshotReport(o: KeyTransferOptions, audit: Reconciliation, parts: ReturnType<CoreService['keyParts']>, actual: boolean): ReportInput {
    const { src, dst, plan } = parts;
    return {
      from: t('transfer.from', { doc: src.name, sheet: src.wb.sheetName(o.from.sheet) }),
      to: t('transfer.from', { doc: dst.name, sheet: dst.wb.sheetName(o.to.sheet) }),
      move: o.move, fill: o.fill, stock: !!o.stock, plan, audit, actual,
      before: plan.writes.map((w) => {
        const value = dst.wb.value(o.to.sheet, w.row, w.col);
        return value && typeof value === 'object' ? value.value : value;
      }),
      sourceBefore: plan.writes.map((w) => {
        const value = src.wb.value(o.from.sheet, w.from.row, w.from.col);
        return value && typeof value === 'object' ? value.value : value;
      }),
    };
  }

  private lastResult() {
    const last = this.lastTransfer;
    if (!last || !this.docs.get(last.options.to.docId)?.h.entries.includes(last.entry)) throw new OpError('noLastTransfer');
    return last;
  }

  async exportKeyReport(o: KeyTransferOptions | null, path: string, filter: ReportFilter = 'all'): Promise<void> {
    return this.queueFile(async () => {
      const destination = resolve(path).toLowerCase();
      const inUse = () => [...this.docs.values()].some((d) =>
        [d.path, d.savedPath].some((p) => p && resolve(p).toLowerCase() === destination));
      if (extname(destination) !== '.xlsx' || inUse()) throw new OpError('reportDestination');
      const audit: Reconciliation = { source: [], targetOnly: [] };
      const parts = o ? this.keyParts(o, audit) : null;
      const report = o && parts ? this.snapshotReport(o, audit, parts, false) : this.lastResult().report;
      const versions = parts && [parts.src.version, parts.dst.version];
      try {
        const data = await reconciliationXlsx(report, filter);
        await writeAtomic(path, data, async () => {
          await this.backupExisting(path);
          if (inUse()) throw new OpError('reportDestination');
          if (parts && versions && (versions[0] !== parts.src.version || versions[1] !== parts.dst.version)) throw new OpError('transferPlanChanged');
        });
      } catch (e) {
        if (e instanceof OpError) throw e;
        throw new OpError('fileWrite', { details: (e as Error).message });
      }
    });
  }

  async keyPreview(o: KeyTransferOptions): Promise<KeyPreviewResult> {
    try {
      const audit: Reconciliation = { source: [], targetOnly: [] };
      const { src, dst, table, plan } = this.keyParts(o, audit);
      const filter = o.reportFilter ?? 'all';
      const lines = audit.source.filter((r) => selected(r, filter));
      const review = lines.slice(0, 100).map(reviewLine);
      const extra = filter === 'all' || filter === 'missing' ? audit.targetOnly : [];
      for (const row of extra.slice(0, 100 - review.length)) {
        review.push({ key: row.key, product: '', result: t('recon.targetOnly'), differences: '', details: '' });
      }
      const name = (headers: string[], c: number) => (headers[c] ? q(headers[c]) : colToLetters(c));
      const tHeaders = dst.wb.hasHeader(o.to.sheet) ? dst.wb.headers(o.to.sheet) : [];
      return {
        ok: true,
        preview: {
          review, reviewCount: lines.length + extra.length,
          count: plan.writes.length,
          rows: plan.rowsTouched,
          busy: plan.busy,
          replaced: plan.replaced,
          added: plan.added,
          missing: plan.missing.slice(0, 20),
          missingTotal: plan.missing.length,
          pairs: plan.pairs.map((p) => ({ from: name(table.headers, p.s), to: name(tHeaders, p.t) })),
          keyFrom: plan.sourceKeys.map((col) => name(table.headers, col)).join(' + '),
          keyTo: plan.targetKeys.map((col) => dst.wb.colLabel(o.to.sheet, col)).join(' + '),
          sourceKeyColumns: plan.sourceKeys,
          targetKeyColumns: plan.targetKeys,
          matched: plan.matched,
          blankKeys: plan.blankKeys,
          duplicatesFrom: plan.duplicatesFrom,
          duplicatesTo: plan.duplicatesTo,
          skippedDuplicates: plan.skippedDuplicates,
          mergedTargets: plan.mergedTargets,
          filteredRows: plan.filteredRows,
          existingRows: plan.existingRows,
          protectedFormulas: plan.protectedFormulas,
          skippedComparison: plan.skippedComparison,
          versions: { from: src.version, to: dst.version },
          missingFormulas: plan.missingFormulas,
          examples: plan.writes.slice(0, 8).map((w) => {
            const numFmt = dst.wb.meta.get(o.to.sheet)?.cells.get(cellKey(w.row, w.col))?.style?.numFmt;
            const fmt = typeof numFmt === 'string' ? numFmt : undefined;
            return {
              from: `${colToLetters(w.from.col)}${w.from.row + 1}`,
              to: `${colToLetters(w.col)}${w.row + 1}`,
              before: formatValue(dst.wb.value(o.to.sheet, w.row, w.col), fmt).slice(0, 120),
              after: formatValue(w.value, fmt ?? w.fmt ?? undefined).slice(0, 120),
            };
          }),
        },
      };
    } catch (e) {
      return { ok: false, error: errorDTO(e) };
    }
  }

  async keyTransfer(o: KeyTransferOptions): Promise<TransferResult> {
    try {
      return this.doKeyTransfer(o);
    } catch (e) {
      return { ok: false, error: errorDTO(e) };
    }
  }

  private doKeyTransfer(o: KeyTransferOptions): TransferResult {
    if (o.requestId && this.completed.has(o.requestId)) throw new OpError('alreadyApplied');
    const audit: Reconciliation = { source: [], targetOnly: [] };
    const parts = this.keyParts(o, audit);
    const { src, dst, table, opts, plan } = parts;
    if (o.askOverwrite && plan.replaced > 0) return { ok: false, confirm: { overwritten: plan.replaced } };
    const snapshot = this.snapshotReport(o, audit, parts, true);
    const remember = () => {
      if (o.requestId) this.completed.add(o.requestId);
      this.lastTransfer = { sourceEntry: this.revision(src), options: structuredClone(o), report: snapshot, entry: dst.h.entries.at(-1)! };
    };
    const ctx = { mergePolicy: 'expand' as const, preparedKeyPlan: plan };
    const srcName = src.wb.sheetName(o.from.sheet);
    const dstName = dst.wb.sheetName(o.to.sheet);
    const shared = opts;

    if (src === dst) {
      // Внутри одного файла — одна транзакция и одна запись истории.
      const r = dst.h.execute(o.label, [{ op: 'transferByKey', params: { sheet: dstName, from: srcName, ...shared, move: o.move } }], ctx);
      dst.version++;
      remember();
      return { ok: true, report: reportDTO(r), docs: [this.info(dst)] };
    }

    // Отмена работает по журналу, а выполненная операция не должна удерживать весь источник в памяти.
    const compact = { label:table.label, headers:table.headers, cols:table.cols, rows:[], fmts:[], rowIds:[] };
    const rIn = dst.h.execute(o.label, [{ op: 'importByKey', params: { sheet: dstName, table:compact, ...shared } }], ctx);
    let rOut: Report | null = null;
    const moved = o.stock ? plan.debits : o.move ? movedKeyCells(plan) : [];
    if (moved.length > 0) {
      try {
        rOut = src.h.execute(o.label, [{ op: o.stock ? 'debitStock' : 'clearCells', params: { sheet: srcName, cells: moved, to: dst.name } }], ctx);
      } catch (e) {
        dst.h.discardLast();
        throw e;
      }
      const eIn = dst.h.entries.at(-1)!;
      const eOut = src.h.entries.at(-1)!;
      this.links.set(eIn, { docId: src.id, docName: src.name, entry: eOut });
      this.links.set(eOut, { docId: dst.id, docName: dst.name, entry: eIn });
      src.version++;
    }
    dst.version++;
    remember();
    const report: Report = rOut ? { ...rIn, steps: [...rOut.steps, ...rIn.steps], notes: [...rOut.notes, ...rIn.notes] } : rIn;
    return { ok: true, report: reportDTO(report), docs: [this.info(dst), this.info(src)] };
  }

  async conditionToNewFile(o: ConditionToNewFile): Promise<TransferResult> {
    try {
      const src = this.get(o.docId);
      const wb = src.wb;
      if (!wb.meta.has(o.sheet)) throw new OpError('sheetNotFound', { name: String(o.sheet) });
      for (const c of o.conditions) wb.resolveColumn(o.sheet, c.column);
      const rows = matchedRows(wb, o.sheet, o.conditions, o.join);
      if (rows.length === 0) throw new OpError('noMatches');
      // Новый файл: лист с тем же именем и копией строки заголовков (с оформлением и ширинами).
      const name = wb.sheetName(o.sheet);
      const { cols } = wb.size(o.sheet);
      const sm = wb.meta.get(o.sheet)!;
      const header = wb.hasHeader(o.sheet);
      const cells = header ? [Array.from({ length: cols }, (_, c) => wb.raw(o.sheet, 0, c))] : [];
      const meta = {
        colWidths: new Map(sm.colWidths),
        cells: new Map(header ? [...sm.cells].filter(([k]) => k.startsWith('0:')).map(([k, v]) => [k, structuredClone(v)] as const) : []),
        frozen: header ? { rows: 1, cols: 0 } : undefined,
      };
      const nwb = Workbook.create([{ name, cells, meta }]);
      const id = `doc${++this.seq}`;
      const fileName = t('doc.newName', { n: ++this.newSeq });
      const nd: Doc = { id, path: '', name: fileName, wb: nwb, h: new History(nwb), losses: [], notes: [], version: 1, savedAt: undefined };
      this.docs.set(id, nd);
      const r = this.doTransfer({
        from: { docId: src.id, sheet: o.sheet, kind: 'rows', rows },
        to: { docId: id, sheet: nwb.order[0], mode: 'insertRows', row: header ? 1 : 0 },
        label: o.label,
        askOverwrite: false,
      });
      if (!r.ok) this.docs.delete(id);
      return r;
    } catch (e) {
      return { ok: false, error: errorDTO(e) };
    }
  }

  // ───────── команды ─────────

  /**
   * Команда пользователя. Порядок: «запомни…»/«забудь…» → свои слова → действия самой программы
   * («отмени», «сохрани») → встроенный разбор. Свои слова раньше встроенных: пользователь главнее.
   */
  async command(docId: string, o: CommandOptions): Promise<CommandResult> {
    const d = this.get(docId);
    try {
      const lesson = teaching(o.text);
      if (lesson) return { ok: false, kind: 'info', message: await this.learn(d, o.sheet, lesson) };
      // Испорченный файл фраз не должен останавливать обычные команды: о нём скажет окно «Мои слова».
      const known = await this.listPhrases().catch(() => [] as PhraseDTO[]);
      if (this.docs.get(d.id) !== d) throw new OpError('docNotFound');
      const headers = d.wb.hasHeader(o.sheet) ? d.wb.headers(o.sheet) : [];
      // Слово, которое означает название столбца, подставляется в кавычках: в названии могут быть «и» и запятые.
      const phrases = known.map((p) => (p.kind === 'word' && headers.some((h) => h && norm(h) === norm(p.command)) ? { ...p, command: `«${p.command}»` } : p));
      const { parts, used } = expandPhrases(o.text, phrases as Phrase[]);
      const first = parts[0];
      if (parts.length === 1 && first && 'text' in first) {
        const cmd = uiCommand(first.text);
        if (cmd) return { ok: false, kind: 'ui', cmd };
        const r = await this.runText(docId, o, first.text);
        if (!used) return r;
        if (!r.ok && r.kind === 'unknown') return { ...r, text: first.text };
        return 'by' in r ? { ...r, by: 'phrase' } : r;
      }
      return this.runParts(d, o, parts);
    } catch (e) {
      return { ok: false, kind: 'error', error: errorDTO(e) };
    }
  }

  /** Команда, часть которой — готовые шаги (выученные у ИИ): всё выполняется одним действием. */
  private runParts(d: Doc, o: CommandOptions, parts: Expanded[]): CommandResult {
    const sheet = d.wb.sheetName(o.sheet);
    const calls: OpCallDTO[] = [];
    for (const p of parts) {
      if ('steps' in p) {
        calls.push(...recipeCalls({ name: p.phrase, created: '', steps: p.steps.map((s) => ({ op: s.op, params: s.params, description: s.description })) }, sheet));
        continue;
      }
      const parsed = parseCommand(p.text, this.parseContext(d, o));
      if (parsed.kind !== 'calls') {
        const example = closestExample(p.text, allExamples());
        return { ok: false, kind: 'unknown', message: t('command.notUnderstood', { example }), example };
      }
      calls.push(...parsed.calls);
    }
    return this.runCalls(d, o.text, calls, 'phrase', o.plan);
  }

  private async learn(d: Doc, sheet: number, lesson: NonNullable<ReturnType<typeof teaching>>): Promise<string> {
    if (lesson.action === 'forget') {
      if (!(await this.listPhrases()).some((p) => samePhrase(p.phrase, lesson.phrase))) throw new OpError('phraseNotFound', { name: lesson.phrase });
      await this.deletePhrase(lesson.phrase);
      return t('phrase.forgotten', { name: lesson.phrase });
    }
    const p = lesson.phrase;
    await this.savePhrase(p);
    const text = t(p.kind === 'word' ? 'phrase.learnedWord' : 'phrase.learned', { name: p.phrase, command: p.command });
    if (p.kind === 'word' || p.command.includes('{')) return text;
    // Сразу говорим, поймёт ли программа эту команду сама, — а не когда пользователь на неё понадеется.
    const check = await this.command(d.id, { sheet, text: p.phrase, plan: true });
    return !check.ok && check.kind === 'unknown' ? `${text} ${t('phrase.needsAi')}` : text;
  }

  // ───────── свои слова и команды ─────────

  private queuePhrase<T>(op: () => Promise<T>): Promise<T> {
    const result = this.phraseQueue.then(op);
    this.phraseQueue = result.catch(() => undefined);
    return result;
  }

  private async loadPhrases(): Promise<Phrase[]> {
    if (this.phrases) return this.phrases;
    try {
      this.phrases = zPhrase.array().parse(JSON.parse(await readFile(this.phrasesFile, 'utf-8')));
    } catch (e) {
      // Непрочитанный файл не перезаписываем: в нём могут быть фразы пользователя.
      if ((e as NodeJS.ErrnoException).code !== 'ENOENT') throw new OpError('phraseStoreRead', { path: this.phrasesFile });
      this.phrases = [];
    }
    return this.phrases;
  }

  private async storePhrases(list: Phrase[]): Promise<PhraseDTO[]> {
    await mkdir(dirname(this.phrasesFile), { recursive: true });
    await writeAtomic(this.phrasesFile, JSON.stringify(list, null, 2));
    this.phrases = list;
    return list as PhraseDTO[];
  }

  async listPhrases(): Promise<PhraseDTO[]> {
    return this.queuePhrase(async () => (await this.loadPhrases()) as PhraseDTO[]);
  }

  async savePhrase(phrase: Omit<PhraseDTO, 'created'> & { created?: string }, oldPhrase?: string): Promise<PhraseDTO[]> {
    const r = zPhrase.safeParse(phrase);
    if (!r.success) throw new OpError('phraseEmpty');
    checkPhrase(r.data);
    for (const step of r.data.steps ?? []) publicOp(step.op);
    return this.queuePhrase(async () => {
      const list = await this.loadPhrases();
      const next = [...list.filter((x) => !samePhrase(x.phrase, r.data.phrase) && !(oldPhrase && samePhrase(x.phrase, oldPhrase))), r.data];
      // Фразы, вызывающие друг друга по кругу, сохранять нельзя: команда никогда не выполнится.
      if (r.data.kind === 'command' && !r.data.steps?.length) expandPhrases(r.data.phrase.replace(/[{}]/g, ''), next);
      return this.storePhrases(next);
    });
  }

  async deletePhrase(phrase: string): Promise<PhraseDTO[]> {
    return this.queuePhrase(async () => this.storePhrases((await this.loadPhrases()).filter((x) => !samePhrase(x.phrase, phrase))));
  }

  private parseContext(d: Doc, o: CommandOptions) {
    const wb = d.wb;
    return {
      sheet: wb.sheetName(o.sheet),
      headers: wb.hasHeader(o.sheet) ? wb.headers(o.sheet) : [],
      sheets: wb.sheetNames(),
      ...wb.size(o.sheet),
      selection: o.selection,
      docs: this.parseDocs(d),
      // Одно слово за разбор ищется в таблице один раз, сколько бы прочтений ни пробовалось.
      findValue: once((word: string) => findValue(wb, o.sheet, word)),
      hasText: once((text: string) => hasText(wb, o.sheet, text)),
    };
  }

  /** Встроенный разбор и выполнение. text — команда после подстановки своих слов; в историю идёт o.text. */
  private async runText(docId: string, o: CommandOptions, text: string): Promise<CommandResult> {
    const d = this.get(docId);
    const wb = d.wb;
    const sheetName = wb.sheetName(o.sheet);
    if (o.requestId && this.completed.has(o.requestId)) return {ok:false, kind:'error',error:errorDTO(new OpError('alreadyApplied'))};
    const ctx = this.parseContext(d, o);
    const parsed=parseLocal(text,ctx);
    try {
      const shop=parsed.kind==='shop'?parsed.action:null;
      const place=(p:{docId:string;sheet:string})=>({docId:p.docId,sheet:this.get(p.docId).wb.sheetId(p.sheet)});
      if (shop) switch(shop.action) {
        case 'transfer': return this.runTransfer(d,shop.params,o.text,o.plan,o.requestId);
        case 'op': {
          const result=this.runCalls(d,o.text,[shop.call],'builtin',o.plan);
          if (result.ok && o.requestId) this.completed.add(o.requestId);
          return result;
        }
        case 'missing': throw new OpError('fileNotFound',{name:shop.name,files:ctx.docs.map(d=>d.name).join(', ')});
        case 'lastReport': case 'selective': return {ok:false,kind:'workshop',action:shop.action};
        case 'reconcile': case 'transferByKey': {
          const from=shop.from && place(shop.from);
          let to=shop.to && place(shop.to);
          if (!to && from?.docId===docId && from.sheet===o.sheet) {
            const next=ctx.docs.flatMap(doc=>doc.sheets.map(s=>({docId:doc.id,sheet:s.name}))).find(s=>s.docId!==docId||s.sheet!==sheetName);
            if (next) to=place(next);
          }
          const {from:ignoredFrom,to:ignoredTo,...preset}=shop.preset??{};
          return {ok:false,kind:'workshop',action:shop.action,from,to,filter:shop.filter,preset};
        }
        case 'again': {
          const last=this.lastResult(), prev=last.options;
          const src=this.get(prev.from.docId), dst=this.get(prev.to.docId);
          if (last.sourceEntry!==this.revision(src) || this.revision(dst)!==last.entry) throw new OpError('transferPlanChanged');
          if (!shop.target && shop.min===undefined) {
            return {ok:false,kind:'workshop',action:'transferByKey',from:prev.from,to:prev.to,preset:prev};
          }
          const options={...prev, requestId:o.requestId, expectedVersions:undefined, label:o.text, to:shop.target?place(shop.target):prev.to};
          if(shop.min!==undefined) {
            const names=src.wb.headers(prev.from.sheet);
            const col=names.find(h=>/^(остаток|остатки|залишок|залишки)$/i.test(h));
            if(!col) throw new OpError('stockFields');
            options.sourceFilter={join:'and',conditions:[{column:col,op:'gt',value:shop.min}]};
          }
          return this.runTransferOpts(d,options,!!o.plan||!!prev.stock||shop.min!==undefined,'builtin');
        }
        case 'unmatched': {
          const last=this.lastResult(), source=this.get(last.options.from.docId);
          if(this.revision(source)!==last.sourceEntry) throw new OpError('transferPlanChanged');
          const rows=last.report.audit.source.filter(r=>!r.writes).map(r=>r.row+1);
          if(!rows.length) throw new OpError('noMatches');
          const call={op:'moveRowsToSheet',params:{sheet:source.wb.sheetName(last.options.from.sheet),rows,copy:true,to:{sheet:freeSheetName(source.wb,t('recon.skippedSheet'))}}};
          return this.runCalls(source,o.text,[call],'builtin',false);
        }
        case 'union': return this.collectBooks(o.text);
      }
    } catch(e) {return {ok:false,kind:'error',error:errorDTO(e)};}
    if(parsed.kind==='shop')throw new OpError('noMatches');
    if (parsed.kind === 'unknown') {
      const examples = allExamples();
      const example = closestExample(text, examples);
      const missing = findMissingPlace(text, { sheet: sheetName, headers: [], sheets: wb.sheetNames(), docs: this.parseDocs(d) });
      if (missing) {
        const files = [...this.docs.values()].map((x) => q(x.name)).join(', ');
        return { ok: false, kind: 'unknown', message: t('command.noPlace', { name: missing, files, sheets: wb.sheetNames().map(q).join(', '), example }), example };
      }
      return { ok: false, kind: 'unknown', message: t('command.notUnderstood', { example }), example };
    }
    if (parsed.kind === 'recipe') {
      return this.runRecipeCalls(d, o.sheet, parsed.name, o.text, o.plan);
    }
    if (parsed.kind === 'transfer') return this.runTransfer(d, parsed.transfer, o.text, o.plan,o.requestId);
    return this.runCalls(d, o.text, parsed.calls, 'builtin', o.plan);
  }

  /** Открытые файлы для разбора команд: названия файлов и листов, заголовки, размеры. */
  private collectBooks(label:string):CommandResult {
    const sources=[...this.docs.values()].map(d=>{
      const sheet=d.wb.order[0];
      if(!d.wb.hasHeader(sheet)) throw new OpError('unionHeaders',{name:d.name});
      const headers=d.wb.headers(sheet);
      const names=headers.map(norm);
      if(names.some(h=>!h)||new Set(names).size!==names.length)throw new OpError('unionHeaders',{name:d.name});
      return {d,sheet,headers,names};
    });
    const titles=new Map<string,string>();
    for(const s of sources) s.names.forEach((n,i)=>{if(!titles.has(n))titles.set(n,s.headers[i]);});
    const cells:(string|number|boolean|null)[][]=[[t('recon.sourceFile'), ...[...titles.values()].map(protectText)]];
    for(const s of sources){
      const cols=[...titles.keys()].map(h=>s.names.indexOf(h));
      const rows=s.d.wb.size(s.sheet).rows;
      for(let row=1;row<rows;row++){
        const data=cols.map(c=>{
          if(c<0)return null;
          const v=s.d.wb.value(s.sheet,row,c);
          return typeof v==='string'?protectText(v):v&&typeof v==='object'?protectText(v.value):v;
        });
        if(data.some(x=>x!==null))cells.push([protectText(s.d.name),...data]);
      }
    }
    const wb=Workbook.create([{name:t('recon.union'),cells}]);
    const id='doc'+(++this.seq);
    const next:Doc={id,path:'',name:t('doc.newName',{n:++this.newSeq}),wb,h:new History(wb),losses:[],notes:[],version:1,savedAt:undefined};
    this.docs.set(id,next);
    return {ok:true,doc:this.info(next),by:'builtin',report:{label,steps:[t('recon.collected',{n:cells.length-1})],calls:[],recipe:[],notes:[],overwritten:0,time:new Date().toISOString()}};
  }

  private parseDocs(current: Doc): ParseDoc[] {
    return [...this.docs.values()].map((x) => ({
      id: x.id,
      name: x.name,
      current: x === current,
      sheets: x.wb.sheetNames().map((name) => {
        const id = x.wb.sheetId(name);
        return { name, ...x.wb.size(id), headers: x.wb.hasHeader(id) ? x.wb.headers(id) : [] };
      }),
    }));
  }

  /** «Переложи значения из файла Т1 в файл Т9 туда, где пусто»: перенос по ключу между файлами из строки команд. */
  private runTransfer(d: Doc, tr: ParsedTransfer, label: string, plan?: boolean, requestId?:string): CommandResult {
    try {
      const src = this.get(tr.from.docId);
      const dst = this.get(tr.to.docId);
      const opts: KeyTransferOptions = {
        from: { docId: src.id, sheet: src.wb.sheetId(tr.from.sheet) },
        to: { docId: dst.id, sheet: dst.wb.sheetId(tr.to.sheet) },
        requestId, key: tr.key,
        fromKey: tr.fromKey,
        columns: tr.columns,
        fill: tr.fill,
        addMissing: tr.addMissing,
        skipDuplicates: tr.skipDuplicates,
        stock: tr.stock, targetFilter: tr.targetFilter, sourceFilter: tr.sourceFilter,
        onlyMissing: tr.onlyMissing,
        keepFormulas: tr.keepFormulas,
        move: tr.move,
        label,
        askOverwrite: false,
      };
      return this.runTransferOpts(d, opts, plan, 'builtin');
    } catch (e) {
      return { ok: false, kind: 'error', error: errorDTO(e) };
    }
  }

  /** Выполняет (или показывает планом) перенос между файлами; by — кто его придумал: разбор команд или ИИ. */
  private runTransferOpts(d: Doc, opts: KeyTransferOptions, plan: boolean | undefined, by: 'builtin' | 'ai'): CommandResult {
    try {
      if (plan) {
        const steps = this.transferSteps(opts);
        const expectedVersions = { from: this.get(opts.from.docId).version, to: this.get(opts.to.docId).version };
        return { ok: false, kind: 'plan', steps, calls: [], by, transfer: { ...opts, expectedVersions } };
      }
      const r = this.doKeyTransfer(opts);
      if (!r.ok) return { ok: false, kind: 'error', error: 'error' in r ? r.error : { message: '' } };
      // Перенос между файлами в рецепт не записывается: внутри него данные другого файла.
      const primary = r.docs.some(x=>x.docId===d.id && (x.docId===opts.to.docId||opts.move||opts.stock)) ? d : this.get(opts.to.docId);
      return { ok: true, report: opts.from.docId === opts.to.docId ? r.report : { ...r.report, recipe: [] }, doc: this.info(primary), docs: r.docs.filter((x) => x.docId !== primary.id), by };
    } catch (e) {
      return { ok: false, kind: 'error', error: errorDTO(e) };
    }
  }

  // ───────── перенос между файлами по плану ИИ ─────────

  /** Файл по названию от ИИ: точное имя (с расширением или без), иначе — по части имени, как в командах. */
  private fileByName(name: string, current: Doc): Doc {
    const docs = [...this.docs.values()];
    const n = norm(stripTableExt(name));
    const exact = docs.filter((x) => norm(stripTableExt(x.name)) === n);
    if (exact.length === 1) return exact[0];
    const parsed = this.parseDocs(current);
    const place = exact.length === 0 ? resolvePlace(name, { sheet: '', headers: [], sheets: [], docs: parsed }, parsed) : null;
    const found = place ? docs.find((x) => x.id === place.docId) : undefined;
    if (!found) throw new OpError('fileNotFound', { name, files: docs.map((x) => q(x.name)).join(', ') });
    return found;
  }

  /** Лист по названию; не названо — лист «по умолчанию»: для текущего файла активный, для другого самый большой. */
  private sheetOf(doc: Doc, name: string | undefined, current: Doc, active: number): number {
    if (name) return doc.wb.sheetId(name);
    if (doc === current) return active;
    return [...doc.wb.order].sort((a, b) => doc.wb.size(b).rows * doc.wb.size(b).cols - doc.wb.size(a).rows * doc.wb.size(a).cols)[0];
  }

  /** Параметры от ИИ → параметры переноса; ошибки — по-русски, чтобы модель могла их исправить. */
  private aiTransferOptions(docId: string, active: number, raw: unknown, label: string): KeyTransferOptions {
    const current = this.get(docId);
    const r = zAiTransfer.safeParse(raw);
    if (!r.success) {
      const details = r.error.issues.map((i) => `${i.path.join('.') || '—'}: ${i.message}`).join('; ');
      throw new OpError('transferBadParams', { details });
    }
    const p: AiTransferParams = r.data;
    if(p.chosen || p.similarity) throw new OpError('manualSimilarity');
    const src = p.from.file ? this.fileByName(p.from.file, current) : current;
    const dst = p.to?.file ? this.fileByName(p.to.file, current) : current;
    return {
      from: { docId: src.id, sheet: this.sheetOf(src, p.from.sheet, current, active) },
      to: { docId: dst.id, sheet: this.sheetOf(dst, p.to?.sheet, current, active) },
      key: p.key,
      fromKey: p.fromKey,
      columns: p.columns,
      fill: p.fill,
      addMissing: p.addMissing,
      skipDuplicates: p.skipDuplicates,
      similarity:p.similarity, chosen:p.chosen, logic:p.logic, stock: p.stock, targetFilter: p.targetFilter, sourceFilter: p.sourceFilter,
      onlyMissing: p.onlyMissing,
      keepFormulas: p.keepFormulas,
      move: p.move,
      label,
      askOverwrite: false,
    };
  }

  /** Выполняет перенос между файлами, который прислал ИИ (после проверки `checkCalls`). */
  async aiTransfer(docId: string, sheet: number, params: unknown, label: string, plan?: boolean): Promise<CommandResult> {
    try {
      return this.runTransferOpts(this.get(docId), this.aiTransferOptions(docId, sheet, params, label), plan, 'ai');
    } catch (e) {
      return { ok: false, kind: 'error', error: errorDTO(e) };
    }
  }

  /** Что сделает перенос между файлами — для показа плана перед выполнением. */
  private transferSteps(o: KeyTransferOptions): string[] {
    const { src, dst, table, plan } = this.keyParts(o);
    const name = (headers: string[], c: number) => (headers[c] ? q(headers[c]) : colToLetters(c));
    return [
      t('plan.transfer.head', {
        from: src.name,
        fromSheet: src.wb.sheetName(o.from.sheet),
        to: dst.name,
        toSheet: dst.wb.sheetName(o.to.sheet),
        keyFrom: plan.sourceKeys.map((col) => name(table.headers, col)).join(' + '),
        keyTo: plan.targetKeys.map((col) => dst.wb.colLabel(o.to.sheet, col)).join(' + '),
      }),
      t('dlg.key.previewText', { count: plan.writes.length, rows: plan.rowsTouched, busy: plan.busy, replaced: plan.replaced, added: plan.added, missing: plan.missing.length }),
      ...(plan.skippedDuplicates ? [t('note.keySkippedDuplicates', { n: plan.skippedDuplicates })] : []),
      ...(plan.mergedTargets ? [t('note.keyMergedTargets', { n: plan.mergedTargets })] : []),
      ...(plan.filteredRows ? [t('note.keyFilteredRows', { n: plan.filteredRows })] : []),
      ...(plan.existingRows ? [t('note.keyExistingRows', { n: plan.existingRows })] : []),
      ...(plan.skippedComparison ? [t('note.keySkippedComparison', { n: plan.skippedComparison })] : []),
      ...(plan.protectedFormulas ? [t('note.keyProtectedFormulas', { n: plan.protectedFormulas })] : []),
      o.stock ? t('plan.stock',{mode:t(`recon.mode.${o.stock.mode}`),reserve:o.stock.reserve}) : t(o.move ? 'plan.transfer.move' : 'plan.transfer.keep', { from: src.name }),
    ];
  }

  /** Выполняет вызовы команды: сразу, одной транзакцией, без вопросов о затирании. */
  private runCalls(d: Doc, label: string, calls: OpCallDTO[], by: 'builtin' | 'recipe' | 'phrase', plan?: boolean): CommandResult {
    try {
      if (plan) return { ok: false, kind: 'plan', steps: d.h.dryRun(calls, { mergePolicy: 'expand' }), calls, by };
      if (calls.length === 1 && calls[0].op === 'transferByKey') {
        const parsed = publicOp('transferByKey').schema.parse(calls[0].params) as Omit<KeyTransferOptions, 'from' | 'to'> & { sheet?: string; from: string };
        const tr = this.doKeyTransfer({ ...parsed, label, from: { docId: d.id, sheet: d.wb.sheetId(parsed.from) }, to: { docId: d.id, sheet: d.wb.sheetId(parsed.sheet) } });
        if (tr.ok) return { ok: true, report: tr.report, doc: this.info(d), by };
        if ('error' in tr) return { ok: false, kind: 'error', error: tr.error };
      }
      const r = d.h.execute(label, calls, { mergePolicy: 'expand' });
      d.version++;
      return { ok: true, report: reportDTO(r), doc: this.info(d), by };
    } catch (e) {
      return { ok: false, kind: 'error', error: errorDTO(e), calls };
    }
  }

  async completions(docId: string, sheet: number) {
    const { wb } = this.get(docId);
    return {
      columns: wb.hasHeader(sheet) ? wb.headers(sheet).filter(Boolean) : [],
      sheets: wb.sheetNames(),
      recipes: (await this.listRecipes()).map((r) => r.name),
      phrases: (await this.listPhrases().catch(() => [])).filter((p) => p.kind === 'command').map((p) => p.phrase),
    };
  }

  // ───────── для ИИ (вызывает главный процесс; сеть — только там) ─────────

  /** Структура книги для ИИ: без значений ячеек, кроме примеров строк, если они включены. */
  async aiContext(docId: string, sheet: number, selection: Rect | undefined, sampleRows: number): Promise<AiBookContext> {
    const ctx = buildAiContext(this.get(docId).wb, sheet, selection, sampleRows);
    // Остальные открытые файлы — только структура (без значений и примеров строк): для переноса между файлами.
    const others = [...this.docs.values()].filter((x) => x.id !== docId);
    if (others.length) ctx.otherFiles = others.map((x) => ({ name: x.name, sheets: buildAiContext(x.wb, x.wb.order[0], undefined, 0).sheets }));
    return ctx;
  }

  /** Каталог операций в виде инструментов (JSON Schema) — внутренние операции сюда не входят. */
  async aiTools(): Promise<ToolDefinition[]> {
    return [...toolDefinitions(), transferToolDefinition()] as ToolDefinition[];
  }

  /**
   * Проверка плана ИИ по схеме и по смыслу: шаги пробно выполняются в транзакции и
   * откатываются. Ошибка — с номером шага, чтобы модель исправила именно его.
   */
  async matchValues(docId: string, calls: OpCallDTO[], sheet: number): Promise<OpCallDTO[]> {
    return matchValues(this.get(docId).wb, calls, sheet);
  }

  async checkCalls(docId: string, calls: OpCallDTO[], sheet?: number): Promise<CheckResult> {
    const d = this.get(docId);
    const manual=calls.findIndex(c=>!!c.params && typeof c.params==='object' && ('chosen' in c.params || 'similarity' in c.params));
    if(manual>=0)return {ok:false,index:manual,error:errorDTO(new OpError('manualSimilarity'))};
    if (calls.some((c) => c.op === TRANSFER_TOOL)) {
      // Перенос между файлов выполняется отдельно от операций одной книги: только одним вызовом.
      if (calls.length !== 1) return { ok: false, index: calls.findIndex((c) => c.op !== TRANSFER_TOOL) < 0 ? 1 : calls.findIndex((c) => c.op !== TRANSFER_TOOL), error: errorDTO(new OpError('transferAlone')) };
      try {
        const o = this.aiTransferOptions(docId, sheet ?? d.wb.order[0], calls[0].params, '');
        return { ok: true, steps: this.transferSteps(o) };
      } catch (e) {
        // Без code и options: уточняющий вопрос пользователю здесь не нужен, модель исправит сама (буквой «#C»).
        const error=errorDTO(e);
        return { ok: false, index: 0, error: {message:error.message,code:error.code?.startsWith('stock')||error.code==='manualSimilarity'?error.code:undefined} };
      }
    }
    const bad = calls.findIndex((c) => !OPERATIONS.some((o) => o.name === c.op));
    if (bad >= 0) return { ok: false, index: bad, error: errorDTO(new OpError('unknownOperation', { name: String(calls[bad].op) })) };
    try {
      return { ok: true, steps: d.h.dryRun(calls, { mergePolicy: 'expand' }) };
    } catch (e) {
      return { ok: false, index: e instanceof TransactionError ? e.failedStep : 0, error: errorDTO(e) };
    }
  }

  // ───────── рецепты ─────────

  private async loadRecipes(): Promise<Recipe[]> {
    if (this.recipes) return this.recipes;
    try {
      const raw: unknown = JSON.parse(await readFile(this.recipesFile, 'utf-8'));
      if (!Array.isArray(raw)) throw new OpError('badRecipeFile');
      this.recipes = raw.map((x) => {
        const r = zRecipe.safeParse(x);
        if (!r.success) throw new OpError('badRecipeFile');
      for (const step of r.data.steps) publicOp(step.op);
        return r.data as Recipe;
      });
    } catch (e) {
      if ((e as NodeJS.ErrnoException).code !== 'ENOENT') throw new OpError('recipeStoreRead');
      if (this.seedPresets) await this.storeRecipes(presetRecipes());
      else this.recipes = [];
    }
    return this.recipes!;
  }

  private queueRecipe<T>(op: () => Promise<T>): Promise<T> {
    const result = this.recipeQueue.then(op);
    this.recipeQueue = result.catch(() => undefined);
    return result;
  }

  /**
   * «Добавить образцы»: недостающие рецепты-образцы (по имени); свои рецепты не трогаются.
   * Без names — основной набор; с names — выбранные рецепты из каталога.
   */
  async addPresetRecipes(names?: string[]): Promise<{ added: number; recipes: RecipeDTO[] }> {
    return this.queueRecipe(async () => {
      const list = await this.loadRecipes();
      const want = names && new Set(names.map((n) => n.trim().toLowerCase()));
      const pool = want ? catalogRecipes().map((e) => e.recipe).filter((r) => want.has(r.name.trim().toLowerCase())) : presetRecipes();
      const missing = pool.filter((p) => !this.findRecipe(list, p.name));
      const recipes = missing.length ? await this.storeRecipes([...list, ...missing]) : list;
      return { added: missing.length, recipes };
    });
  }

  private async storeRecipes(list: Recipe[]): Promise<RecipeDTO[]> {
    await mkdir(dirname(this.recipesFile), { recursive: true });
    await writeAtomic(this.recipesFile, JSON.stringify(list, null, 2));
    this.recipes = list;
    return list;
  }

  private findRecipe(list: Recipe[], name: string): Recipe | undefined {
    const n = name.trim().toLowerCase();
    return list.find((r) => r.name.trim().toLowerCase() === n);
  }

  async listRecipes(): Promise<RecipeDTO[]> {
    return this.queueRecipe(() => this.loadRecipes());
  }

  async saveRecipe(recipe: RecipeDTO, oldName?: string): Promise<RecipeDTO[]> {
    const r = zRecipe.safeParse(recipe);
    if (!r.success) throw new OpError('badRecipe', { name: recipe.name ?? '' });
    for (const step of r.data.steps) publicOp(step.op);
    return this.queueRecipe(async () => {
      const list = await this.loadRecipes();
      const replaced = this.findRecipe(list, oldName ?? recipe.name);
      const conflict = this.findRecipe(list, recipe.name);
      if (oldName && conflict && conflict !== replaced) throw new OpError('recipeConflict', { name: recipe.name });
      return this.storeRecipes([...list.filter((x) => x !== replaced && x !== conflict), r.data as Recipe]);
    });
  }

  async deleteRecipe(name: string): Promise<RecipeDTO[]> {
    return this.queueRecipe(async () => this.storeRecipes((await this.loadRecipes()).filter((x) => x.name !== name)));
  }

  async runRecipe(docId: string, sheet: number, name: string): Promise<CommandResult> {
    return this.runRecipeCalls(this.get(docId), sheet, name, t('recipe.label', { name }));
  }

  private async runRecipeCalls(d: Doc, sheet: number, name: string, label: string, plan?: boolean): Promise<CommandResult> {
    const recipe = this.findRecipe(await this.listRecipes(), name);
    if (this.docs.get(d.id) !== d) throw new OpError('docNotFound');
    if (!recipe) {
      const err = new OpError('recipeNotFound', { name });
      return { ok: false, kind: 'error', error: errorDTO(err) };
    }
    let calls: OpCallDTO[];
    try {
      calls = recipeCalls(recipe, d.wb.sheetName(sheet));
    } catch (e) {
      return { ok: false, kind: 'error', error: errorDTO(e) };
    }
    return this.runCalls(d, label, calls, 'recipe', plan);
  }

  async exportRecipes(path: string, names: string[]): Promise<void> {
    const list = (await this.listRecipes()).filter((r) => names.includes(r.name));
    try {
      await writeAtomic(path, JSON.stringify(list, null, 2));
    } catch (e) {
      throw new OpError('fileWrite', { details: (e as Error).message });
    }
  }

  async importRecipes(path: string): Promise<{ added: number; recipes: RecipeDTO[] }> {
    let raw: unknown;
    try {
      raw = JSON.parse(await readFile(path, 'utf-8'));
    } catch (e) {
      throw new OpError('fileRead', { details: (e as Error).message });
    }
    const items = Array.isArray(raw) ? raw : [raw];
    const valid = items.map((x) => {
      const r = zRecipe.safeParse(x);
      if (!r.success) throw new OpError('badRecipeFile');
      return r.data as Recipe;
    });
    return this.queueRecipe(async () => {
      const list = [...(await this.loadRecipes())];
      for (const rec of valid) {
        let name = rec.name;
        for (let i = 2; this.findRecipe(list, name); i++) name = `${rec.name} (${i})`;
        list.push({ ...rec, name });
      }
      return { added: valid.length, recipes: await this.storeRecipes(list) };
    });
  }

  async history(docId: string): Promise<{ items: HistoryItem[]; undone: number }> {
    const h = this.get(docId).h;
    const item = (e: (typeof h.entries)[number]): HistoryItem => ({
      label: e.report.label,
      steps: e.report.steps,
      time: e.report.time.toISOString(),
    });
    return { items: [...h.entries.map(item), ...h.undoneEntries.map(item)], undone: h.undoneEntries.length };
  }

  /** «<имя> (изменено).xlsx» рядом с исходным файлом — исходник по умолчанию не трогаем. */
  async suggestSavePath(docId: string): Promise<string> {
    const d = this.get(docId);
    if (!d.path) return join(homedir(), 'Documents', d.name);
    const base = basename(d.path, extname(d.path));
    return join(dirname(d.path), `${base}${t('save.suffix')}.xlsx`);
  }

  private async backupExisting(path: string) {
    if (!(await exists(path))) return;
    await mkdir(this.backupDir, { recursive: true });
    const stamp = new Date().toISOString().replace(/[:.]/g, '-');
    const suffix = randomUUID().slice(0, 8);
    const name = basename(path, extname(path)) + ' ' + stamp + '-' + suffix + extname(path);
    await copyFile(path, join(this.backupDir, name));
  }

  async save(docId: string, path: string): Promise<DocInfo> {
    return this.queueFile(async () => {
      const d = this.get(docId);
      const revision = this.revision(d);
      // Программа пишет только xlsx: содержимое xlsx под именем .xls или .mxl не откроет ни Excel, ни 1С.
      if (extname(path).toLowerCase() !== '.xlsx') throw new OpError('saveExtension');
      try {
        const data = await writeXlsx(d.wb);
        await writeAtomic(path, data, () => this.backupExisting(path));
        d.savedPath = path;
      } catch (e) {
        throw new OpError('fileWrite', { details: (e as Error).message });
      }
      d.savedAt = revision;
      if (this.revision(d) === revision) await this.clearRecovery(d);
      return this.info(d);
    });
  }
}

async function exists(p: string): Promise<boolean> {
  try {
    await stat(p);
    return true;
  } catch (e) {
    if ((e as NodeJS.ErrnoException).code === 'ENOENT') return false;
    throw e;
  }
}

function reportDTO(r: ReturnType<History['execute']>): ReportDTO {
  // Внутренние шаги содержат снимок всей книги-источника. Они нужны только журналу ядра.
  const internal = r.calls.some((c) => !OPERATIONS.some((op) => op.name === c.op));
  return { ...r, ...(internal ? { calls: [], recipe: [] } : {}), time: r.time.toISOString() };
}

export function errorDTO(e: unknown): ErrorDTO {
  const cause = e instanceof TransactionError ? e.cause : e;
  if (cause instanceof OpError) return { message: cause.message, code: cause.code, options: cause.options, params: cause.params };
  return { message: t('err.unexpected', { details: cause instanceof Error ? cause.message : String(cause) }) };
}

const argb = (c: unknown): string | undefined => {
  const v = (c as { argb?: string } | undefined)?.argb;
  return typeof v === 'string' && v.length >= 6 ? `#${v.slice(-6)}` : undefined;
};

/** Стиль ExcelJS → то, что умеет рисовать таблица. */
export function styleView(st: Record<string, unknown>): StyleView | null {
  const out: StyleView = {};
  const font = st.font as Record<string, unknown> | undefined;
  if (font) {
    if (font.bold) out.b = true;
    if (font.italic) out.i = true;
    if (font.underline) out.u = true;
    if (font.strike) out.s = true;
    if (typeof font.size === 'number' && font.size !== 11) out.size = font.size;
    const c = argb(font.color);
    if (c && c !== '#000000') out.color = c;
  }
  const fill = st.fill as Record<string, unknown> | undefined;
  if (fill && fill.type === 'pattern' && fill.pattern === 'solid') out.bg = argb(fill.fgColor);
  const al = st.alignment as Record<string, unknown> | undefined;
  if (al) {
    if (al.horizontal === 'center' || al.horizontal === 'centerContinuous') out.h = 'center';
    else if (al.horizontal === 'right') out.h = 'right';
    else if (al.horizontal === 'left') out.h = 'left';
    if (al.vertical === 'top') out.v = 'top';
    else if (al.vertical === 'middle') out.v = 'middle';
    if (al.wrapText) out.wrap = true;
  }
  const b = st.border as Record<string, { style?: string; color?: unknown } | undefined> | undefined;
  if (b) {
    const side = (s?: { style?: string; color?: unknown }) => (s?.style ? (argb(s.color) ?? '#000000') : undefined);
    const border: StyleView['border'] = [side(b.top), side(b.right), side(b.bottom), side(b.left)];
    if (border.some(Boolean)) out.border = border;
  }
  if (!out.bg) delete out.bg;
  return Object.keys(out).length ? out : null;
}
