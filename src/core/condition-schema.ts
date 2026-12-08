import { z } from 'zod';
import { t } from './i18n';
import { CONDITION_OPS } from '../shared/conditions';

export const zCondOp = z.enum(CONDITION_OPS).describe(t('schema.condOp'));

export const zCondition = z.object({
  column: z.string().min(1).describe(t('schema.column')),
  op: zCondOp,
  value: z.union([z.string(), z.number()]).optional().describe(t('schema.condValue')),
});

export type { CondOp } from '../shared/conditions';
export type Condition = z.infer<typeof zCondition>;
