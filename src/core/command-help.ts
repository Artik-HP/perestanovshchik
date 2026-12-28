// Справка «Все встроенные команды»: примеры по группам из ru.json.
// Те же примеры служат подсказкой «Пример похожей команды» для непонятой команды,
// поэтому справка и подсказка не расходятся.
import { t } from './i18n';

export const COMMAND_HELP_GROUPS = ['speech', 'columns', 'rows', 'arrange', 'sort', 'condition', 'pick', 'reshape', 'ranges', 'sheets', 'keys', 'files', 'stock', 'tidy', 'combined'] as const;

export interface HelpGroup {
  id: (typeof COMMAND_HELP_GROUPS)[number];
  title: string;
  examples: string[];
}

export function commandHelp(): HelpGroup[] {
  return COMMAND_HELP_GROUPS.map((id) => ({
    id,
    title: t(`help.cmd.${id}.title`),
    examples: t(`help.cmd.${id}.items`).split('|'),
  }));
}

/** Все примеры подряд — для поиска ближайшего к непонятой команде. */
export const allExamples = (): string[] => commandHelp().flatMap((g) => g.examples);
