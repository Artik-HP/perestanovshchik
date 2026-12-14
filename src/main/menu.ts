// Главное меню окна. Все подписи — из ru.json; пункты присылают команду в окно.
import { Menu, type BrowserWindow, type MenuItemConstructorOptions } from 'electron';
import { t } from '../core/i18n';
import { MENU } from '../shared/commands';

export function buildMenu(win: BrowserWindow, enabled: Record<string, boolean> = {}): Menu {
  const template: MenuItemConstructorOptions[] = MENU.map((m) => ({
    label: t(m.menu),
    submenu: m.items.map((it) =>
      it === '-'
        ? { type: 'separator' as const }
        : {
            label: t(`cmd.${it.cmd}`),
            accelerator: it.key,
            // Сочетание показывается в меню, но нажатия обрабатывает окно (один обработчик на клавишу).
            registerAccelerator: false,
            enabled: enabled[it.cmd] ?? true,
            click: () => {
              if (win.isDestroyed() || win.webContents.isDestroyed()) return;
              if (it.cmd === 'quit') win.close();
              else win.webContents.send('menu', it.cmd);
            },
          },
    ),
  }));
  return Menu.buildFromTemplate(template);
}
