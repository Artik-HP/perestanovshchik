// Команды программы и их горячие клавиши — общий список для меню, подсказок и окна «Горячие клавиши».

export interface CommandDef {
  cmd: string;
  key?: string;
}

export const MENU: { menu: string; items: (CommandDef | '-')[] }[] = [
  {
    menu: 'menu.file',
    items: [
      { cmd: 'open', key: 'CmdOrCtrl+O' },
      { cmd: 'save', key: 'CmdOrCtrl+S' },
      { cmd: 'saveAs', key: 'CmdOrCtrl+Shift+S' },
      { cmd: 'recover' },
      '-',
      { cmd: 'settings' },
      '-',
      { cmd: 'closeDoc', key: 'CmdOrCtrl+W' },
      { cmd: 'quit' },
    ],
  },
  {
    menu: 'menu.edit',
    items: [
      { cmd: 'undo', key: 'CmdOrCtrl+Z' },
      { cmd: 'redo', key: 'CmdOrCtrl+Y' },
      '-',
      { cmd: 'cut', key: 'CmdOrCtrl+X' },
      { cmd: 'copy', key: 'CmdOrCtrl+C' },
      { cmd: 'paste', key: 'CmdOrCtrl+V' },
      { cmd: 'pasteShift', key: 'CmdOrCtrl+Shift+V' },
      { cmd: 'cancelCut', key: 'Escape' },
      '-',
      { cmd: 'selectAll', key: 'CmdOrCtrl+A' },
    ],
  },
  {
    menu: 'menu.move',
    items: [
      { cmd: 'rowsUp', key: 'Alt+Shift+Up' },
      { cmd: 'rowsDown', key: 'Alt+Shift+Down' },
      { cmd: 'colsLeft', key: 'Alt+Shift+Left' },
      { cmd: 'colsRight', key: 'Alt+Shift+Right' },
      '-',
      { cmd: 'toStart', key: 'Alt+Shift+Home' },
      { cmd: 'toEnd', key: 'Alt+Shift+End' },
      { cmd: 'swap' },
      '-',
      { cmd: 'sheetLeft' },
      { cmd: 'sheetRight' },
    ],
  },
  {
    menu: 'menu.commands',
    items: [
      { cmd: 'commandBar', key: 'CmdOrCtrl+K' },
      { cmd: 'toggleLog', key: 'CmdOrCtrl+J' },
      '-',
      { cmd: 'templates', key: 'CmdOrCtrl+T' },
      { cmd: 'phrases', key: 'CmdOrCtrl+Shift+T' },
      '-',
      { cmd: 'recordRecipe', key: 'CmdOrCtrl+Shift+R' },
      { cmd: 'recipes', key: 'CmdOrCtrl+R' },
      '-',
      { cmd: 'commandHelp', key: 'CmdOrCtrl+Shift+K' },
      { cmd: 'aiConnect' },
    ],
  },
  {
    menu: 'menu.data',
    items: [
      { cmd: 'columnOrder' },
      { cmd: 'rowOrder' },
      { cmd: 'moveByCondition' },
      { cmd: 'moveDuplicates' },
      { cmd: 'moveBlankRows' },
      { cmd: 'moveRowsToSheet' },
      '-',
      { cmd: 'selective' },
      { cmd: 'reconcile' },
      { cmd: 'stock' },
      { cmd: 'lastReport' },
      { cmd: 'transferByKey' },
      { cmd: 'moveValues' },
      { cmd: 'moveByList' },
      { cmd: 'orderLike' },
      { cmd: 'appendRows' },
      '-',
      { cmd: 'groupRows' },
      { cmd: 'splitSheets' },
      { cmd: 'splitByCount' },
      { cmd: 'packColumn' },
      { cmd: 'fillDown' },
      '-',
      { cmd: 'transpose' },
      { cmd: 'moveByAddress' },
      '-',
      { cmd: 'sheetToFile' },
      { cmd: 'sendToOther' },
      { cmd: 'copyToOther' },
    ],
  },
  {
    menu: 'menu.table',
    items: [
      { cmd: 'topRows' },
      { cmd: 'everyNth' },
      { cmd: 'rowsByText' },
      '-',
      { cmd: 'columnsToSheet' },
      { cmd: 'blankColumns' },
      { cmd: 'splitColumn' },
      { cmd: 'joinColumns' },
      '-',
      { cmd: 'wrapList' },
      { cmd: 'columnsToRows' },
      { cmd: 'rowsToColumns' },
      { cmd: 'combineRows' },
      { cmd: 'averageRows' },
      { cmd: 'listInCell' },
      { cmd: 'splitToRows' },
      { cmd: 'insertTotals' },
      { cmd: 'shiftTable' },
      '-',
      { cmd: 'columnsToSheets' },
      { cmd: 'copySheet' },
      { cmd: 'collectSheets' },
    ],
  },
  {
    menu: 'menu.arrange',
    items: [
      { cmd: 'mixRows' },
      { cmd: 'alternateRows' },
      { cmd: 'randomRows' },
      { cmd: 'rowsNear' },
      { cmd: 'rowsBetween' },
      { cmd: 'dealRows' },
      { cmd: 'spaceRows' },
      '-',
      { cmd: 'columnsLike' },
      { cmd: 'columnsByTotal' },
      { cmd: 'columnsByText' },
      { cmd: 'stackColumns' },
      { cmd: 'swapValues' },
      { cmd: 'shiftValues' },
      '-',
      { cmd: 'orderSheets' },
      { cmd: 'sheetsSideBySide' },
    ],
  },
  {
    menu: 'menu.view',
    items: [
      { cmd: 'splitView' },
      { cmd: 'switchPane', key: 'F6' },
      '-',
      { cmd: 'zoomIn', key: 'CmdOrCtrl+=' },
      { cmd: 'zoomOut', key: 'CmdOrCtrl+-' },
      { cmd: 'zoomReset', key: 'CmdOrCtrl+0' },
      '-',
      { cmd: 'theme' },
      { cmd: 'toggleHistory', key: 'CmdOrCtrl+H' },
    ],
  },
  {
    menu: 'menu.help',
    items: [{ cmd: 'help', key: 'F1' }, { cmd: 'shortcuts', key: 'CmdOrCtrl+/' }, '-', { cmd: 'openDemo' }],
  },
];

/** Пункты меню «Таблица» и «Расстановка» открывают окно заготовок сразу на нужной: поля уже заполнены по таблице. */
export const TEMPLATE_COMMANDS: Record<string, string> = {
  topRows: 'rows-8',
  everyNth: 'rows-9',
  rowsByText: 'rows-10',
  columnsToSheet: 'columns-9',
  blankColumns: 'columns-10',
  splitColumn: 'reshape-1',
  joinColumns: 'reshape-2',
  wrapList: 'reshape-3',
  columnsToRows: 'reshape-4',
  rowsToColumns: 'reshape-5',
  combineRows: 'reshape-6',
  shiftTable: 'reshape-7',
  copySheet: 'sheets-3',
  collectSheets: 'sheets-4',
  splitToRows: 'reshape-8',
  insertTotals: 'reshape-9',
  columnsToSheets: 'reshape-10',
  listInCell: 'reshape-11',
  averageRows: 'reshape-12',
  mixRows: 'rows-12',
  alternateRows: 'rows-13',
  randomRows: 'rows-14',
  rowsNear: 'rows-15',
  rowsBetween: 'rows-16',
  dealRows: 'rows-17',
  spaceRows: 'rows-18',
  columnsLike: 'columns-11',
  columnsByTotal: 'columns-12',
  columnsByText: 'columns-13',
  stackColumns: 'columns-14',
  swapValues: 'columns-15',
  shiftValues: 'columns-16',
  sheetsSideBySide: 'sheets-5',
  orderSheets: 'sheets-6',
};

/** Действия мышью — для окна «Горячие клавиши». */
export const MOUSE_ACTIONS = ['mouse.drag', 'mouse.shiftDrag', 'mouse.ctrlDrag', 'mouse.altDrag', 'mouse.ctrlWheel'];

/** «CmdOrCtrl+Shift+Up» → «Ctrl+Shift+↑» для показа пользователю. */
export function keyLabel(key: string): string {
  return key
    .replace('CmdOrCtrl', 'Ctrl')
    .replace(/\bUp\b/, '↑')
    .replace(/\bDown\b/, '↓')
    .replace(/\bLeft\b/, '←')
    .replace(/\bRight\b/, '→')
    .replace('Escape', 'Esc')
    .replace('=', '+')
    .replace('++', '+=');
}

export function keyOf(cmd: string): string | undefined {
  for (const m of MENU) for (const it of m.items) if (it !== '-' && it.cmd === cmd) return it.key;
  return undefined;
}
