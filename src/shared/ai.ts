// Типы обмена «окно ↔ главный процесс» для ИИ. Ключа OpenRouter здесь нет и быть не может:
// окно может только передать новый ключ в главный процесс, но не получить его обратно.

export type SampleRows = 0 | 5 | 20;

export interface AiSettingsView {
  enabled: boolean;
  model: string;
  /** Модель по умолчанию из resources/ai/defaults.json. */
  defaultModel: string;
  /** Повторять неудавшуюся команду резервной сильной моделью. */
  strong: boolean;
  strongModel: string;
  sampleRows: SampleRows;
  /** Пользователь нажал «Понятно, включить» в окне о передаче данных. */
  consent: boolean;
  hasKey: boolean;
  /** Ключ задан переменной окружения OPENROUTER_API_KEY (в настройках не хранится). */
  keyFromEnv: boolean;
}

export interface AiSettingsPatch {
  enabled?: boolean;
  model?: string;
  /** supported_parameters выбранной модели (из списка моделей). */
  modelParams?: string[];
  sampleRows?: SampleRows;
  consent?: boolean;
  strong?: boolean;
}

export interface AiModelView {
  id: string;
  name: string;
  promptPrice: number | null;
  completionPrice: number | null;
  free: boolean;
  tools: boolean;
  json: boolean;
  context: number;
  params: string[];
}

export interface AiKeyCheck {
  ok: boolean;
  message: string;
}

/** Итог окна «Подключить ИИ»: ключ проверен, сохранён, ИИ включён — или понятная причина отказа. */
export interface AiConnectResult extends AiKeyCheck {
  view: AiSettingsView;
}

export interface AiCommandRequest {
  docId: string;
  sheet: number;
  text: string;
  selection?: { r1: number; c1: number; r2: number; c2: number };
  plan?: boolean;
}

/** Что сообщить в журнале о работе ИИ. */
export interface AiUsageView {
  model: string;
  cost?: number;
}
