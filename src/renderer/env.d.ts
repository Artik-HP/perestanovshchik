// Импорт CSS обрабатывает Vite.
declare module '*.css';
// Текст инструкции для встроенной справки (F1) — импортируется как строка.
declare module '*.md?raw' {
  const text: string;
  export default text;
}
