// «Настройки → ИИ». Ключ вводится здесь, но сразу уходит в главный процесс и из окна стирается:
// прочитать сохранённый ключ окно не может.
import { useMemo, useState } from 'react';
import { t } from '../core/i18n';
import { HelpDot } from './tips';
import type { AiModelView, AiSettingsPatch, AiSettingsView, SampleRows } from '../shared/ai';

const price = (m: AiModelView) => {
  if (m.free) return t('ai.model.free');
  if (m.promptPrice === null || m.completionPrice === null) return t('ai.model.priceUnknown');
  const f = (v: number) => `$${v < 0.1 ? v.toFixed(3) : v.toFixed(2)}`;
  return t('ai.model.price', { input: f(m.promptPrice), output: f(m.completionPrice) });
};

export interface AiDraft {
  enabled: boolean;
  model: string;
  modelParams?: string[];
  sampleRows: SampleRows;
  strong: boolean;
}

/** Раздел «ИИ» окна настроек. draft — то, что применится по «Применить». */
export function AiSettingsSection({
  view,
  draft,
  onView,
  onDraft,
}: {
  view: AiSettingsView;
  draft: AiDraft;
  onView: (v: AiSettingsView) => void;
  onDraft: (d: AiDraft) => void;
}) {
  const [key, setKey] = useState('');
  const [keyStatus, setKeyStatus] = useState<{ ok: boolean; text: string } | null>(null);
  const [models, setModels] = useState<AiModelView[] | null>(null);
  const [modelsError, setModelsError] = useState('');
  const [loading, setLoading] = useState(false);
  const [askConsent, setAskConsent] = useState(false);
  const [busyKey, setBusyKey] = useState(false);

  const found = useMemo(() => {
    if (!models) return [];
    const q = draft.model.trim().toLowerCase();
    const list = q ? models.filter((m) => m.id.toLowerCase().includes(q) || m.name.toLowerCase().includes(q)) : models;
    return list.slice(0, 60);
  }, [models, draft.model]);

  const run = async (f: () => Promise<void>) => {
    setBusyKey(true);
    try {
      await f();
    } catch (e) {
      setKeyStatus({ ok: false, text: e instanceof Error ? e.message.replace(/^Error invoking remote method '[^']+': (Error: )?/, '') : String(e) });
    } finally {
      setBusyKey(false);
    }
  };

  return (
    <fieldset className="ai-settings">
      <legend>{t('ai.settings.title')}</legend>

      <label className="form-row" data-tip="ai.enabled">
        <input
          type="checkbox"
          data-testid="ai-enabled"
          checked={draft.enabled}
          disabled={!view.hasKey}
          onChange={(e) => {
            if (e.target.checked && !view.consent) setAskConsent(true);
            else onDraft({ ...draft, enabled: e.target.checked });
          }}
        />
        {t('ai.settings.enabled')}
        <HelpDot id="ai.enabled" />
      </label>
      {!view.hasKey && <p className="hint">{t('ai.settings.needKey')}</p>}

      {askConsent && (
        <div className="consent" data-testid="ai-consent">
          <b>{t('ai.consent.title')}</b>
          <p>{t('ai.consent.text')}</p>
          <div className="form-row">
            <button
              type="button"
              className="primary"
              onClick={() =>
                run(async () => {
                  onView(await window.api.ai.setSettings({ consent: true }));
                  onDraft({ ...draft, enabled: true });
                  setAskConsent(false);
                })
              }
            >
              {t('ai.consent.ok')}
            </button>
            <button type="button" onClick={() => setAskConsent(false)}>
              {t('dlg.cancel')}
            </button>
          </div>
        </div>
      )}

      <div className="form-row">
        <span className="form-label">{t('ai.settings.key')}</span>
        <input
          type="password"
          data-testid="ai-key"
          data-tip="ai.key"
          autoComplete="off"
          spellCheck={false}
          placeholder={view.keyFromEnv ? t('ai.settings.keyFromEnv') : view.hasKey ? t('ai.settings.keySaved') : t('ai.settings.keyPlaceholder')}
          value={key}
          disabled={view.keyFromEnv}
          onChange={(e) => setKey(e.target.value)}
        />
        <button
          type="button"
          data-testid="ai-save-key"
          data-tip="ai.saveKey"
          disabled={!key.trim() || busyKey}
          onClick={() =>
            run(async () => {
              const v = await window.api.ai.setKey(key);
              setKey(''); // ключ в окне не держим
              onView(v);
              setKeyStatus({ ok: true, text: t('ai.settings.keyStored') });
            })
          }
        >
          {t('ai.settings.saveKey')}
        </button>
        <button
          type="button"
          data-testid="ai-check-key"
          data-tip="ai.checkKey"
          disabled={!view.hasKey || busyKey}
          onClick={() =>
            run(async () => {
              const r = await window.api.ai.checkKey();
              setKeyStatus({ ok: r.ok, text: r.message });
            })
          }
        >
          {t('ai.settings.checkKey')}
        </button>
        {view.hasKey && !view.keyFromEnv && (
          <button
            type="button"
            disabled={busyKey}
            onClick={() =>
              run(async () => {
                const v = await window.api.ai.setKey(null);
                onView(v);
                onDraft({ ...draft, enabled: false });
                setKeyStatus({ ok: true, text: t('ai.settings.keyRemoved') });
              })
            }
          >
            {t('ai.settings.removeKey')}
          </button>
        )}
      </div>
      {keyStatus && (
        <p className={keyStatus.ok ? 'hint' : 'hint error'} data-testid="ai-key-status">
          {keyStatus.text}
        </p>
      )}

      <div className="form-row">
        <span className="form-label">{t('ai.settings.model')}</span>
        <input
          data-testid="ai-model"
          data-tip="ai.model"
          spellCheck={false}
          value={draft.model}
          placeholder={view.defaultModel}
          onChange={(e) => onDraft({ ...draft, model: e.target.value, modelParams: undefined })}
        />
        <button
          type="button"
          disabled={loading}
          onClick={async () => {
            setLoading(true);
            setModelsError('');
            const r = await window.api.ai.models();
            setLoading(false);
            if (r.ok) setModels(r.models);
            else setModelsError(r.message);
          }}
        >
          {loading ? t('ai.settings.loading') : t('ai.settings.loadModels')}
        </button>
        <button type="button" onClick={() => onDraft({ ...draft, model: view.defaultModel, modelParams: undefined })}>
          {t('ai.settings.defaultModel')}
        </button>
      </div>
      <p className="hint">{t('ai.settings.modelHint')}</p>
      {modelsError && <p className="hint error">{modelsError}</p>}
      {models && (
        <ul className="model-list" role="listbox" aria-label={t('ai.settings.model')}>
          {found.length === 0 && <li className="hint">{t('ai.settings.noModels')}</li>}
          {found.map((m) => (
            <li key={m.id} role="option" aria-selected={m.id === draft.model} className={m.id === draft.model ? 'current' : ''}>
              <button type="button" onClick={() => onDraft({ ...draft, model: m.id, modelParams: m.params })}>
                <span className="model-name">{m.name}</span>
                <span className="model-id">{m.id}</span>
                <span className={m.free ? 'model-price free' : 'model-price'}>{price(m)}</span>
                {!m.tools && <span className="model-price">{t('ai.model.jsonOnly')}</span>}
              </button>
            </li>
          ))}
        </ul>
      )}

      <label className="form-row" data-tip="ai.strong">
        <input type="checkbox" data-testid="ai-strong" checked={draft.strong} onChange={(e) => onDraft({ ...draft, strong: e.target.checked })} />
        {t('ai.settings.strong', { model: view.strongModel })}
        <HelpDot id="ai.strong" />
      </label>
      <p className="hint">{t('ai.settings.strongHint')}</p>

      <label className="form-row">
        <span className="form-label">{t('ai.settings.samples')}</span>
        <select data-testid="ai-samples" data-tip="ai.samples" value={draft.sampleRows} onChange={(e) => onDraft({ ...draft, sampleRows: Number(e.target.value) as SampleRows })}>
          <option value={0}>{t('ai.settings.samples.0')}</option>
          <option value={5}>{t('ai.settings.samples.5')}</option>
          <option value={20}>{t('ai.settings.samples.20')}</option>
        </select>
      </label>
      <p className="hint">{t('ai.settings.samplesHint')}</p>
    </fieldset>
  );
}

/** Что отправить в главный процесс по «Применить». */
export function aiPatch(view: AiSettingsView, d: AiDraft): AiSettingsPatch {
  const p: AiSettingsPatch = { sampleRows: d.sampleRows };
  if (d.model.trim() && d.model.trim() !== view.model) {
    p.model = d.model.trim();
    if (d.modelParams) p.modelParams = d.modelParams;
  }
  if (d.enabled !== view.enabled) p.enabled = d.enabled;
  if (d.strong !== view.strong) p.strong = d.strong;
  return p;
}
