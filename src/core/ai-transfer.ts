// Перенос значений между ФАЙЛАМИ для ИИ. Это не операция каталога: она затрагивает две книги сразу,
// а операции работают внутри одной. Поэтому ИИ видит её как отдельный инструмент, а выполняет
// сервис (так же, как перенос из строки команд и из окна «Перенести значения по ключу…»).
// Содержимое второго файла ИИ не получает — только структуру: имя, листы, заголовки.
import { z } from 'zod';
import { t } from './i18n';
import { keySelectiveFields, zColumnSpec, zKeyColumns } from './key-schema';

export const TRANSFER_TOOL = 'transferBetweenFiles';

const zPlace = (what: string) =>
  z.object({
    file: z.string().min(1).optional().describe(t('schema.ai.file', { what })),
    sheet: z.string().min(1).optional().describe(t('schema.ai.sheet', { what })),
  });

export const zAiTransfer = z.object({
  from: zPlace(t('schema.ai.whatFrom')).describe(t('schema.ai.from')),
  to: zPlace(t('schema.ai.whatTo')).optional().describe(t('schema.ai.to')),
  key: zKeyColumns.optional().describe(t('schema.ai.key')),
  fromKey: zKeyColumns.optional().describe(t('schema.ai.fromKey')),
  columns: z.array(zColumnSpec).min(1).optional().describe(t('schema.ai.columns')),
  fill: z.enum(['empty', 'all']).default('empty').describe(t('schema.ai.fill')),
  addMissing: z.boolean().default(false).describe(t('schema.ai.addMissing')),
  skipDuplicates: z.boolean().default(false).describe(t('schema.skipKeyDuplicates')),
  ...keySelectiveFields,
  move: z.boolean().default(false).describe(t('schema.ai.move')),
});

export type AiTransferParams = z.infer<typeof zAiTransfer>;

/** Инструмент в том же формате, что и операции каталога (tools OpenRouter). */
export function transferToolDefinition() {
  return {
    type: 'function' as const,
    function: {
      name: TRANSFER_TOOL,
      description: `${t('op.transferBetweenFiles.title')}. ${t('op.transferBetweenFiles.desc')}`,
      parameters: z.toJSONSchema(zAiTransfer, { io: 'input' }),
    },
  };
}
