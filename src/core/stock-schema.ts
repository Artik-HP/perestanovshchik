import { z } from 'zod';
import { t } from './i18n';

export const zStock = z.object({
  mode: z.enum(['fixed', 'topUp', 'surplus', 'balance']),
  amount: z.number().nonnegative().default(0),
  reserve: z.number().nonnegative().default(0),
  below: z.number().nonnegative().optional(),
  precision: z.number().int().min(0).max(3).default(0),
}).describe(t('schema.stock'));
export type Stock = z.infer<typeof zStock>;
