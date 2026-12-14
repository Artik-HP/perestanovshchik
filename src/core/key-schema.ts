import { zStock } from './stock-schema';
import { z } from 'zod';
import { zColumn } from './ops/common';
import { zCondition } from './condition-schema';
import { t } from './i18n';

export const zKeyFill = z.enum(['empty', 'all', 'emptyOrZero', 'higher', 'lower']).default('empty').describe(t('schema.keyFill'));
export type KeyFill = z.infer<typeof zKeyFill>;

export const zColumnSpec = z.union([zColumn, z.object({ from: zColumn, to: zColumn })]);
export const zKeyColumns = z.union([zColumn, z.array(zColumn).min(1)]);
export type ColumnSpec = z.infer<typeof zColumnSpec>;
export type KeyColumns = z.infer<typeof zKeyColumns>;

export const zSourceFilter = z.object({
  conditions: z.array(zCondition).min(1),
  join: z.enum(['and', 'or']).default('and').describe(t('schema.join')),
}).describe(t('schema.keySourceFilter'));

export const keySelectiveFields = {
  similarity:z.number().int().min(60).max(100).optional().describe(t('schema.similarity')),
  chosen:z.array(z.object({source:z.string(),target:z.string()})).optional(),
  logic:z.string().max(512).optional().describe(t('recon.logicHint')),
  stock: zStock.optional(),
  targetFilter: zSourceFilter.optional(),
  sourceFilter: zSourceFilter.optional(),
  onlyMissing: z.boolean().default(false).describe(t('schema.keyOnlyMissing')),
  keepFormulas: z.boolean().default(false).describe(t('schema.keyKeepFormulas')),
};

export type SelectiveKeyOptions = Partial<z.infer<z.ZodObject<typeof keySelectiveFields>>>;
