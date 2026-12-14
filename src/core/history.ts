// История и транзакции: набор вызовов операций выполняется целиком или не выполняется вовсе.
import { OpError } from './errors';
import { t } from './i18n';
import { getOp, parseParams } from './ops/registry';
import { recipeCall } from './recipes';
import type { OpContext } from './ops/types';
import type { Journal, Workbook } from './workbook';

export interface OpCall {
  op: string;
  params: unknown;
}

export interface Report {
  /** Текст команды или название ручного действия. */
  label: string;
  /** «Столбец „Цена“ перемещён после „Количество“» — по одному на шаг. */
  steps: string[];
  overwritten: number;
  notes: string[];
  /** Исполненные вызовы с проверенными параметрами. */
  calls: OpCall[];
  /** Те же вызовы в виде для рецепта: столбцы — названиями заголовков, без «текущего листа». */
  recipe: OpCall[];
  time: Date;
}

export interface HistoryEntry {
  report: Report;
  journal: Journal;
  context: OpContext;
  replay?: true;
}

export class TransactionError extends Error {
  constructor(
    public readonly cause: unknown,
    public readonly failedStep: number,
  ) {
    super(cause instanceof Error ? cause.message : String(cause));
    this.name = 'TransactionError';
  }
}

export class OverwriteRequired extends Error {
  constructor(public readonly overwritten: number) {
    super('overwrite confirmation required');
  }
}

export class History {
  private done: HistoryEntry[] = [];
  private undone: HistoryEntry[] = [];

  constructor(private readonly wb: Workbook) {}

  get entries(): readonly HistoryEntry[] {
    return this.done;
  }

  /** Отменённые действия, ближайшее к текущему состоянию — первым. */
  get undoneEntries(): readonly HistoryEntry[] {
    return [...this.undone].reverse();
  }

  get canUndo(): boolean {
    return this.done.length > 0;
  }

  get canRedo(): boolean {
    return this.undone.length > 0;
  }

  /**
   * Выполняет вызовы как одну транзакцию. При ошибке на любом шаге откатывает уже сделанные
   * шаги и бросает TransactionError (внутри — OpError с понятным текстом).
   */
  execute(label: string, calls: OpCall[], ctx: OpContext = { mergePolicy: 'expand' }, askOverwrite = false): Report {
    const wb = this.wb;
    const steps: string[] = [];
    const notes: string[] = [];
    const checked: OpCall[] = [];
    const recipe: OpCall[] = [];
    let overwritten = 0;
    wb.beginTx();
    let i = 0;
    try {
      for (; i < calls.length; i++) {
        const op = getOp(calls[i].op);
        const params = parseParams(op, calls[i].params);
        op.check(wb, params, ctx);
        recipe.push(recipeCall(wb, { op: op.name, params }));
        const res = op.apply(wb, params, ctx);
        steps.push(res.description);
        notes.push(...res.notes);
        overwritten += res.overwritten;
        checked.push({ op: op.name, params });
      }
      if (askOverwrite && overwritten > 0) throw new OverwriteRequired(overwritten);
    } catch (e) {
      this.rollback(wb.endTx());
      if (e instanceof OverwriteRequired) throw e;
      throw new TransactionError(e, i);
    }
    const journal = wb.endTx();
    // Шаг без изменений содержимого (например, порядок листов) не очищает «повтор» HF сам.
    if (journal.hfCount === 0) wb.hf.clearRedoStack();
    if (overwritten > 0) notes.push(t('report.overwritten', { n: overwritten }));
    const report: Report = { label, steps, overwritten, notes, calls: checked, recipe, time: new Date() };
    this.done.push({ report, journal, context: { ...ctx } });
    this.undone = []; // как в Excel: новое действие обнуляет «Повторить»
    return report;
  }

  /** Проверка без выполнения: выполняем и откатываем. Нужна для режима «Показывать план». */
  dryRun(calls: OpCall[], ctx: OpContext = { mergePolicy: 'expand' }): string[] {
    this.wb.beginTx();
    const steps: string[] = [];
    let i = 0;
    try {
      for (; i < calls.length; i++) {
        const op = getOp(calls[i].op);
        const p = parseParams(op, calls[i].params);
        op.check(this.wb, p, ctx);
        steps.push(op.apply(this.wb, p, ctx).description);
      }
    } catch (e) {
      throw new TransactionError(e, i); // номер шага нужен, чтобы сказать ИИ, какой шаг исправить
    } finally {
      this.rollback(this.wb.endTx());
    }
    return steps;
  }

  undo(): Report | null {
    const e = this.done.pop();
    if (!e) return null;
    for (let k = 0; k < e.journal.hfCount; k++) this.wb.hf.undo();
    this.wb.swapJournal(e.journal);
    this.undone.push(e);
    return e.report;
  }

  redo(): Report | null {
    const e = this.undone.at(-1);
    if (!e) return null;
    if (e.replay) {
      // Пробные действия могли заменить стек HF. Точные параметры и контекст прежнего
      // действия сохранены, поэтому восстанавливаем его журнал с того же состояния.
      this.wb.beginTx();
      try {
        for (const c of e.report.calls) {
          const op = getOp(c.op);
          op.check(this.wb, c.params, e.context);
          op.apply(this.wb, c.params, e.context);
        }
      } catch (error) {
        this.rollback(this.wb.endTx());
        throw error;
      }
      e.journal = this.wb.endTx();
      delete e.replay;
    } else {
      for (let k = 0; k < e.journal.hfCount; k++) this.wb.hf.redo();
      this.wb.swapJournal(e.journal);
    }
    this.undone.pop();
    this.done.push(e);
    return e.report;
  }

  /** Отменить последнее действие без возможности «Повторить» (пользователь отказался от подтверждения). */
  discardLast(): void {
    if (this.undo()) {
      this.undone.pop();
      this.wb.hf.clearRedoStack();
    }
  }

  /** Клик по пункту «Истории»: вернуть состояние сразу после пункта index (-1 — исходное). */
  undoTo(index: number): void {
    if (!Number.isInteger(index) || index < -1) return;
    while (this.done.length > index + 1) this.undo();
    while (this.done.length < index + 1 && this.undone.length > 0) this.redo();
  }

  private rollback(j: Journal): void {
    for (let k = 0; k < j.hfCount; k++) this.wb.hf.undo();
    this.wb.swapJournal(j);
    if (j.hfCount > 0) {
      this.wb.hf.clearRedoStack();
      for (const entry of this.undone) if (entry.journal.hfCount > 0) entry.replay = true;
    }
  }
}

export function isOpError(e: unknown): e is OpError {
  return e instanceof OpError || (e instanceof TransactionError && e.cause instanceof OpError);
}
