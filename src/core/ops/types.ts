import type { z } from 'zod';
import type { Workbook } from '../workbook';

/** Как поступать, если перемещение разрезает объединённую ячейку. */
export type MergePolicy = 'ask' | 'expand' | 'unmerge';

export interface OpContext {
  /** Ручные действия — 'ask' (диалог), команды и ИИ — 'expand'. */
  mergePolicy: MergePolicy;
  /** Только для одиночного шага сервиса, в пределах одного синхронного вызова. */
  preparedKeyPlan?: import('./keys').KeyPlan;
}

export interface OpResult {
  /** Что сделано, по-русски: «Столбец „Цена“ перемещён после „Количество“». */
  description: string;
  /** Сколько непустых ячеек затёрто. */
  overwritten: number;
  /** Дополнительные пометки для отчёта (расширено выделение и т. п.). */
  notes: string[];
}

/**
 * Операция каталога. Единый контракт для мыши, клавиатуры, меню, команд, рецептов и ИИ.
 * Отмена общая для всех операций — журнал транзакции (см. history.ts), поэтому отдельной
 * функции undo у операции нет: она не может «забыть» откатить часть изменений.
 */
export interface Operation<S extends z.ZodType = z.ZodType> {
  name: string;
  /** Название для меню. */
  title: string;
  /** Описание для справки и для ИИ. */
  description: string;
  /** Параметры: из этой схемы получается и проверка, и JSON Schema для ИИ. */
  schema: S;
  /** Проверка по смыслу (листы и столбцы существуют, диапазоны в пределах листа). Бросает OpError. */
  check(wb: Workbook, p: z.infer<S>, ctx: OpContext): void;
  /** Выполнение. Вызывается только внутри транзакции. */
  apply(wb: Workbook, p: z.infer<S>, ctx: OpContext): OpResult;
}

export function defineOp<S extends z.ZodType>(op: Operation<S>): Operation<S> {
  return op;
}
