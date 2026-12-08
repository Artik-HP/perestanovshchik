import { t } from './i18n';

export interface Choice {
  label: string;
  value: string;
}

/**
 * Понятная пользователю ошибка операции. Текст берётся из ru.json по коду.
 * options — варианты для уточняющего вопроса (неоднозначный столбец, объединённая ячейка).
 */
export class OpError extends Error {
  constructor(
    public readonly code: string,
    public readonly params: Record<string, string | number> = {},
    public readonly options?: Choice[],
  ) {
    super(t(`err.${code}`, params));
    this.name = 'OpError';
  }
}
