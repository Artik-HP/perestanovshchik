// Какие файлы программа открывает. Один список для диалога, командной строки, команд и сервиса.
export const TABLE_EXTENSIONS = [
  'xlsx', 'xlsm', 'xls', 'ods', 'mxl', 'csv', 'txt', 'pdf', 'docx', 'htm', 'html',
] as const;

const EXT_RE = new RegExp(`\\.(?:${TABLE_EXTENSIONS.join('|')})$`, 'i');

export const isTableFile = (name: string): boolean => EXT_RE.test(name);
/** «Т1.mxl» → «Т1»: файлы в командах называют без расширения. */
export const stripTableExt = (name: string): string => name.replace(EXT_RE, '');
