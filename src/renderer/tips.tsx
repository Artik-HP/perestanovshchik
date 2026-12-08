// Подсказки при наведении мыши («мини-справочки») и кнопки «?».
//
// Как это устроено. Любой элемент окна может иметь атрибут data-tip="код": тогда при наведении
// (или при фокусе с клавиатуры) через полсекунды рядом появляется карточка с текстами из ru.json:
//   tip.<код>.title — название, tip.<код>.text — что это, tip.<код>.how — как с этим работать.
// Сочетание клавиш — атрибут data-tip-key. Обычный атрибут title тоже показывается этой карточкой
// (вместо серой подсказки браузера), чтобы всё выглядело одинаково.
// Кнопка «?» (HelpDot) показывает ту же карточку по щелчку и держит её, пока не щёлкнуть мимо.
// Подсказки при наведении отключаются в «Настройки»; «?» работает всегда.
import { useLayoutEffect, useRef, useState } from 'react';
import { hasKey, t } from '../core/i18n';

interface TipContent {
  title: string;
  text: string;
  how: string;
  key: string;
}

/** Тексты подсказки по коду; null — для такого кода текста нет. */
export function tipContent(id: string, key = ''): TipContent | null {
  if (!hasKey(`tip.${id}.text`)) return null;
  return {
    title: hasKey(`tip.${id}.title`) ? t(`tip.${id}.title`) : '',
    text: t(`tip.${id}.text`),
    how: hasKey(`tip.${id}.how`) ? t(`tip.${id}.how`) : '',
    key,
  };
}

interface Shown {
  content: TipContent;
  /** Опорная точка: у элемента — середина нижнего края, у «следящих» подсказок — указатель мыши. */
  x: number;
  y: number;
  top: number;
  follow: boolean;
}

/** Элемент, у которого есть что показать. Сначала data-tip, затем обычный title. */
function tipTarget(target: EventTarget | null): HTMLElement | null {
  return target instanceof Element ? target.closest<HTMLElement>('[data-tip],[data-tip-text],[title]') : null;
}

/** Забирает title себе, чтобы браузер не показывал свою серую подсказку поверх нашей. */
function stashTitle(el: HTMLElement): void {
  const title = el.getAttribute('title');
  if (!title) return;
  el.dataset.tipText = title;
  el.removeAttribute('title');
  // Название для экранных дикторов не должно пропасть вместе с title.
  if (!el.getAttribute('aria-label') && !el.textContent?.trim()) el.setAttribute('aria-label', title);
}

function resolve(el: HTMLElement): TipContent | null {
  const id = el.dataset.tip;
  if (id) return tipContent(id, el.dataset.tipKey ?? '');
  const text = el.dataset.tipText;
  return text ? { title: '', text, how: '', key: '' } : null;
}

/** Один на всё окно: слушает мышь и клавиатуру и рисует карточку. */
export function TipLayer({ hoverEnabled }: { hoverEnabled: boolean }) {
  const [shown, setShown] = useState<Shown | null>(null);
  const box = useRef<HTMLDivElement>(null);

  useLayoutEffect(() => {
    setShown(null);
    let timer: number | undefined;
    let cur: { el: HTMLElement; sig: string } | null = null;
    let pinned = false;
    let pointer = { x: 0, y: 0 };

    const hide = () => {
      window.clearTimeout(timer);
      cur = null;
      pinned = false;
      setShown(null);
    };
    const show = (el: HTMLElement) => {
      if (!el.isConnected) return;
      const content = resolve(el);
      if (!content) return;
      const r = el.getBoundingClientRect();
      const follow = el.dataset.tipFollow !== undefined;
      setShown({ content, follow, x: follow ? pointer.x : r.left + r.width / 2, y: follow ? pointer.y + 18 : r.bottom + 8, top: r.top });
    };
    /** Наведение или фокус: запланировать показ. */
    const consider = (target: EventTarget | null, delay: number) => {
      if (pinned) return;
      if (!hoverEnabled) {
        if (cur) hide();
        return;
      }
      const el = tipTarget(target);
      if (!el) {
        if (cur) hide();
        return;
      }
      stashTitle(el);
      const sig = el.dataset.tip ?? el.dataset.tipText ?? '';
      if (!sig) {
        if (cur) hide();
        return;
      }
      if (cur && cur.el === el && cur.sig === sig) return;
      hide();
      cur = { el, sig };
      timer = window.setTimeout(() => show(el), delay);
    };

    const onOver = (e: MouseEvent) => {
      pointer = { x: e.clientX, y: e.clientY };
      // Пока зажата кнопка мыши (перетаскивание, выделение), подсказки не нужны.
      if (e.buttons !== 0) return;
      consider(e.target, 500);
    };
    const onMove = (e: MouseEvent) => {
      pointer = { x: e.clientX, y: e.clientY };
      if (e.buttons !== 0) {
        if (cur && !pinned) hide();
        return;
      }
      // Тот же элемент, но подсказка сменилась (в таблице она зависит от места под указателем).
      consider(e.target, 500);
    };
    const onOut = (e: MouseEvent) => {
      if (cur && !pinned && tipTarget(e.target) === cur.el && tipTarget(e.relatedTarget) !== cur.el) hide();
    };
    const onFocus = (e: FocusEvent) => {
      if (e.target instanceof HTMLElement && e.target.matches(':focus-visible')) consider(e.target, 300);
    };
    const onClick = (e: MouseEvent) => {
      const el = e.target instanceof Element ? e.target.closest<HTMLElement>('[data-tip-click]') : null;
      if (!el) return;
      if (pinned && cur?.el === el) {
        hide();
        return;
      }
      hide();
      pointer = { x: e.clientX, y: e.clientY };
      cur = { el, sig: el.dataset.tip ?? '' };
      pinned = true;
      show(el);
    };
    const onDown = (e: Event) => {
      // Щелчок по самой «?» обработает onClick; любой другой — убирает карточку.
      if (pinned && cur && e.target instanceof Node && cur.el.contains(e.target)) return;
      hide();
    };
    const onKey = () => hide();

    document.addEventListener('mouseover', onOver);
    document.addEventListener('mouseout', onOut);
    document.addEventListener('mousemove', onMove);
    document.addEventListener('focusin', onFocus);
    document.addEventListener('click', onClick);
    document.addEventListener('mousedown', onDown, true);
    document.addEventListener('keydown', onKey, true);
    document.addEventListener('wheel', onKey, { capture: true, passive: true });
    document.addEventListener('scroll', onKey, true);
    document.documentElement.addEventListener('mouseleave', hide);
    window.addEventListener('blur', hide);
    return () => {
      window.clearTimeout(timer);
      document.removeEventListener('mouseover', onOver);
      document.removeEventListener('mouseout', onOut);
      document.removeEventListener('mousemove', onMove);
      document.removeEventListener('focusin', onFocus);
      document.removeEventListener('click', onClick);
      document.removeEventListener('mousedown', onDown, true);
      document.removeEventListener('keydown', onKey, true);
      document.removeEventListener('wheel', onKey, true);
      document.removeEventListener('scroll', onKey, true);
      document.documentElement.removeEventListener('mouseleave', hide);
      window.removeEventListener('blur', hide);
    };
  }, [hoverEnabled]);

  // Ставим карточку так, чтобы она целиком помещалась в окне: под элементом, а если снизу тесно — над ним.
  useLayoutEffect(() => {
    const el = box.current;
    if (!el || !shown) return;
    const r = el.getBoundingClientRect();
    const margin = 6;
    let left = shown.follow ? shown.x + 6 : shown.x - r.width / 2;
    left = Math.max(margin, Math.min(left, window.innerWidth - r.width - margin));
    let top = shown.y;
    if (top + r.height > window.innerHeight - margin) top = Math.max(margin, (shown.follow ? shown.y - 36 : shown.top - 8) - r.height);
    el.style.left = `${left}px`;
    el.style.top = `${top}px`;
    el.style.visibility = 'visible';
  }, [shown]);

  if (!shown) return null;
  const c = shown.content;
  return (
    <div ref={box} className="tip" role="tooltip" data-testid="tip" style={{ visibility: 'hidden' }}>
      {(c.title || c.key) && (
        <div className="tip-head">
          {c.title && <b>{c.title}</b>}
          {c.key && <kbd>{c.key}</kbd>}
        </div>
      )}
      <div className="tip-text">{c.text}</div>
      {c.how && (
        <div className="tip-how">
          <span>{t('tip.howLabel')}</span> {c.how}
        </div>
      )}
    </div>
  );
}

/** Маленькая кнопка «?»: щелчок показывает карточку с объяснением, повторный — убирает. */
export function HelpDot({ id }: { id: string }) {
  if (!hasKey(`tip.${id}.text`)) return null;
  return (
    <button type="button" className="help-dot" data-tip={id} data-tip-click="" aria-label={t('tip.what')}>
      ?
    </button>
  );
}
