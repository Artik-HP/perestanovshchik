// Ускорение не меняет результат: те же действия сравниваются с обычной библиотекой и с обычным путём переноса.
import { HyperFormula, type RawCellContent } from 'hyperformula';
import { describe, expect, it } from 'vitest';
import { speedUp } from '../src/core/hf-speed';
import { sortRowsInBulk } from '../src/core/bulk-rows';
import { History } from '../src/core/history';
import { HF_CONFIG, Workbook } from '../src/core/workbook';

/** Повторяемые «случайные» числа: упавший тест можно запустить снова с тем же набором. */
function dice(seed: number): (n: number) => number {
  let s = seed;
  return (n) => {
    s = (s * 1103515245 + 12345) % 2147483648;
    return Math.floor((s / 2147483648) * n);
  };
}

/** Содержимое книги. Обычная библиотека на формулах массива иногда падает сама — ускоренная обязана падать так же. */
const read = (hf: HyperFormula) =>
  [() => hf.getAllSheetsSerialized(), () => hf.getAllSheetsValues()].map((f) => {
    try {
      return f();
    } catch (e) {
      return (e as Error).message;
    }
  });

const book = (withArray: boolean): Record<string, RawCellContent[][]> => ({
  A: Array.from({ length: 12 }, (_, r) => [r, `т${r}`, `=A${r + 1}*2`, r === 5 ? '=SUM(A1:A5)' : null]),
  B: [['=SUM(A!A1:A12)', '=A!C3', withArray ? '=TRANSPOSE(A!A1:A3)' : 1], ['x', '=B1+1', null]],
});

describe('Ускорение HyperFormula', () => {
  it('включается на установленной версии библиотеки', () => {
    expect(speedUp(HyperFormula.buildEmpty(HF_CONFIG))).toEqual({ redo: true, arrays: true });
  });

  it.each([1, 2, 3, 4, 5, 6])('случайные действия, отмены и повторы дают то же, что обычная библиотека (набор %i)', (seed) => {
    const roll = dice(seed * 7919);
    const plain = HyperFormula.buildFromSheets(book(seed % 2 === 0), HF_CONFIG);
    const fast = HyperFormula.buildFromSheets(book(seed % 2 === 0), HF_CONFIG);
    speedUp(fast);
    for (let step = 0; step < 60; step++) {
      const [kind, r, n, c, to] = [roll(8), roll(10), 1 + roll(2), roll(4), roll(12)];
      const act = (hf: HyperFormula): string => {
        try {
          if (kind === 0) hf.removeRows(0, [r, n]);
          else if (kind === 1) hf.moveRows(0, r, n, to);
          else if (kind === 2) hf.addRows(0, [r, n]);
          else if (kind === 3) hf.batch(() => [0, 1, 2].forEach((i) => hf.setCellContents({ sheet: 0, row: r + i, col: c }, i === 1 ? `=SUM(A1:A${to + 1})` : i)));
          else if (kind === 4) hf.setCellContents({ sheet: 1, row: 4, col: c }, seed % 3 === 0 ? '=TRANSPOSE(A!A1:A2)' : null);
          else if (kind === 5 && hf.isThereSomethingToRedo()) hf.redo();
          else if (hf.isThereSomethingToUndo()) hf.undo();
          return 'ok';
        } catch (e) {
          return (e as Error).message;
        }
      };
      expect(act(fast), `шаг ${step}`).toBe(act(plain));
      expect(read(fast), `шаг ${step}`).toEqual(read(plain));
    }
  });
});

const rows = (n: number): RawCellContent[][] => [
  ['Товар', 'Цена', 'Код', 'Статус'],
  ...Array.from({ length: n }, (_, i): RawCellContent[] => [`т${i}`, i % 7 === 0 ? null : i / 2, `'00${i}`, i % 2 ? 'да' : 'нет']),
];
const styled = (n: number) => {
  const cells = new Map(Array.from({ length: n }, (_, i) => [`${i + 1}:1`, { style: { numFmt: `0.${'0'.repeat(i % 5)}` } }] as const));
  return { cells, rowHeights: new Map([[3, 40], [n - 1, 55]]), merges: [{ r1: 6, c1: 0, r2: 6, c2: 1 }] };
};

describe('Перенос множества разбросанных строк', () => {
  // Формула на соседнем листе заставляет идти обычным путём — результаты обязаны совпасть.
  const make = (formula: boolean) => {
    const wb = Workbook.create([{ name: 'Л', cells: rows(240), meta: styled(240) as never }, { name: 'Ф', cells: [[formula ? '=1+1' : 2]] }]);
    return { wb, history: new History(wb) };
  };
  const state = (wb: Workbook) => {
    const m = wb.meta.get(0)!;
    return { cells: wb.hf.getSheetSerialized(0), values: wb.hf.getSheetValues(0), fmt: [...m.cells].sort(), heights: [...m.rowHeights].sort(), merges: m.merges };
  };

  it.each<['start' | 'end', string]>([
    ['end', 'eq'],
    ['start', 'eq'],
    ['end', 'ne'],
  ])('%s, %s: быстрый и обычный путь дают одно и то же, отмена возвращает всё', (to, op) => {
    const [fast, plain] = [make(false), make(true)];
    const before = state(fast.wb);
    for (const x of [fast, plain]) x.history.execute('тест', [{ op: 'moveRowsByCondition', params: { conditions: [{ column: 'Статус', op, value: 'да' }], to } }]);
    expect(state(fast.wb)).toEqual(state(plain.wb));
    expect(state(fast.wb)).not.toEqual(before);
    fast.history.undo();
    expect(state(fast.wb)).toEqual(before);
    fast.history.redo();
    expect(state(fast.wb)).toEqual(state(plain.wb));
  });

  it('8000 разбросанных строк — на другой лист, в конец и обратно за секунды, а не минуты', () => {
    const wb = Workbook.create([{ name: 'Л', cells: rows(16000) }]);
    const history = new History(wb);
    const start = performance.now();
    for (const to of [{ sheet: 'Архив' }, 'end'] as const) {
      history.execute('тест', [{ op: 'moveRowsByCondition', params: { conditions: [{ column: 'Статус', op: 'eq', value: 'да' }], to } }]);
      history.undo();
    }
    expect(performance.now() - start).toBeLessThan(10_000);
  }, 60_000);

  it('диапазон в формуле не замедляет перенос 15 000 разбросанных строк', () => {
    const cells = rows(30000);
    cells[1][3] = '=SUM(B2:B30001)';
    const wb = Workbook.create([{ name: 'Л', cells }, { name: 'Ф', cells: [["=SUM('Л'!B3:B20000)"]] }]);
    const history = new History(wb);
    const start = performance.now();
    history.execute('тест', [{ op: 'moveRowsByCondition', params: { sheet: 'Л', conditions: [{ column: 'Статус', op: 'eq', value: 'да' }], to: 'end' } }]);
    history.undo();
    expect(performance.now() - start).toBeLessThan(5_000);
  }, 60_000);
});

describe('Разбросанные строки и формулы', () => {
  const N = 90;
  /** slow: ссылка на строки целиком («9:10») заставляет идти обычным путём, по одному куску. */
  const make = (seed: number, slow: boolean) => {
    const roll = dice(seed * 104729);
    const line = () => 2 + roll(N);
    const pair = () => [line(), line()].sort((a, b) => a - b);
    const cells: RawCellContent[][] = [['Т', 'Ц', 'К', 'Сумма', 'Флаг', 'Ссылка']];
    for (let i = 0; i < N; i++) {
      const [a, b] = pair();
      const kinds = [`=B${line()}`, `=$B$${line()}+1`, `=SUM(B${a}:C${b})`, `=SUM(B$2:B${i + 2})`, `='Ф'!A${1 + roll(5)}*2`, `=IF(B${line()}>3,"B2:B5",C${line()})`, 7, '=SUM(B:B)', '=SUM(Prices)+Rate_x'];
      cells.push([`т${i}`, i, roll(9), `=B${i + 2}*C${i + 2}`, roll(2) ? 'да' : 'нет', kinds[roll(kinds.length)]]);
    }
    const [a, b] = pair();
    const wb = Workbook.create([{ name: 'Л', cells }, { name: 'Ф', cells: [[`=SUM('Л'!B2:B${N + 1})`], [`='Л'!D${line()}`], [`=SUM('Л'!C${a}:D${b})`], [5], ['=A4+1'], ['=SUM(Prices)'], ["=COUNTA('Л'!E:E)"]] }, ...(slow ? [{ name: 'Путь', cells: [[1], [`=SUM('Путь'!9:10)`]] }] : [])]);
    const [c, d] = pair();
    wb.hf.addNamedExpression('Prices', `='Л'!$B$${c}:$B$${d}`);
    wb.hf.addNamedExpression('Rate_x', 5);
    return { wb, history: new History(wb) };
  };
  const all = (wb: Workbook) => [...['Prices', 'Rate_x'].map((n) => wb.hf.getNamedExpressionFormula(n) ?? wb.hf.getNamedExpressionValue(n)), ...wb.order.filter((id) => wb.sheetName(id) !== 'Путь').map((id) => [wb.sheetName(id), wb.hf.getSheetFormulas(id).map((r) => r.map((x) => x ?? null)), wb.hf.getSheetValues(id)])];

  it('книга со ссылкой на строки целиком действительно идёт обычным путём', () => {
    const { wb } = make(1, true);
    wb.beginTx();
    expect(sortRowsInBulk(wb, 0, Array.from({ length: N + 1 }, (_, i) => i))).toBe(false);
  });

  it.each(Array.from({ length: 12 }, (_, i) => i + 1))('ссылки и значения такие же, как при переносе по одному куску (набор %i)', (seed) => {
    const byFlag = (to: unknown) => ({ op: 'moveRowsByCondition', params: { sheet: 'Л', conditions: [{ column: 'Флаг', op: 'eq', value: 'да' }], to } });
    const some = Array.from({ length: N / 2 - 3 }, (_, i) => i * 2 + 2 + (seed % 2));
    for (const call of [byFlag('end'), byFlag('start'), byFlag({ sheet: 'Архив' }), { op: 'moveRows', params: { sheet: 'Л', rows: some, target: { before: 40 + seed } } }]) {
      const [fast, slow] = [make(seed, false), make(seed, true)];
      const before = all(fast.wb);
      for (const x of [fast, slow]) x.history.execute('тест', [call]);
      expect(all(fast.wb), JSON.stringify(call)).toEqual(all(slow.wb));
      fast.history.undo();
      expect(all(fast.wb)).toEqual(before);
      fast.history.redo();
      expect(all(fast.wb)).toEqual(all(slow.wb));
    }
  });

  it.each([1, 2, 3, 4, 5, 6])('пустые строки одним куском дают то же, что вставка по одной (набор %i)', (seed) => {
    const [fast, slow] = [make(seed, false), make(seed, true)];
    const before = all(fast.wb);
    for (const x of [fast, slow]) x.history.execute('тест', [{ op: 'spaceRows', params: { sheet: 'Л', every: 2 + (seed % 3) } }]);
    expect(all(fast.wb)).toEqual(all(slow.wb));
    fast.history.undo();
    expect(all(fast.wb)).toEqual(before);
    fast.history.redo();
    expect(all(fast.wb)).toEqual(all(slow.wb));
  });

  it.each([1, 2, 3, 4, 5, 6])('сортировка одним куском даёт то же, что setRowOrder библиотеки (набор %i)', (seed) => {
    const roll = dice(seed * 1299709);
    const order = Array.from({ length: N + 1 }, (_, i) => i);
    for (let i = N; i > 1; i--) {
      const j = 1 + roll(i);
      [order[i], order[j]] = [order[j], order[i]];
    }
    const [fast, slow] = [make(seed, false).wb, make(seed, false).wb];
    for (const wb of [fast, slow]) wb.beginTx();
    expect(sortRowsInBulk(fast, 0, order)).toBe(true);
    slow.mutate(() => slow.hf.setRowOrder(0, order));
    expect(all(fast)).toEqual(all(slow));
    fast.hf.undo();
    slow.hf.undo();
    expect(all(fast)).toEqual(all(slow));
  });

  it('диапазон с запасом («B2:B500») после переноса по-прежнему охватывает все строки', () => {
    const cells: RawCellContent[][] = [['Т', 'Ц', 'Флаг'], ...Array.from({ length: 100 }, (_, i): RawCellContent[] => [`т${i}`, 1, i % 2 ? 'да' : 'нет'])];
    const wb = Workbook.create([{ name: 'Л', cells }, { name: 'Ф', cells: [["=SUM('Л'!B2:B120)"]] }]);
    new History(wb).execute('тест', [{ op: 'moveRowsByCondition', params: { conditions: [{ column: 'Флаг', op: 'eq', value: 'да' }], to: 'end' } }]);
    expect([wb.raw(1, 0, 0), wb.value(1, 0, 0)]).toEqual(["=SUM('Л'!B2:B120)", 100]);
    // Перенесённые строки стоят сразу за остальными, а не после пустого запаса.
    expect(wb.size(0)).toEqual({ rows: 101, cols: 3 });
    expect([wb.value(0, 50, 2), wb.value(0, 51, 2), wb.value(0, 100, 2)]).toEqual(['нет', 'да', 'да']);
  });

  it('строка с формулой в каждой из 3000 строк: перенос и отмена — секунды', () => {
    const cells: RawCellContent[][] = [['Т', 'Ц', 'К', 'Сумма', 'Флаг'], ...Array.from({ length: 3000 }, (_, i): RawCellContent[] => [`т${i}`, i, 2, `=B${i + 2}*C${i + 2}`, i % 2 ? 'да' : 'нет'])];
    const wb = Workbook.create([{ name: 'Л', cells }]);
    const history = new History(wb);
    const start = performance.now();
    for (const to of ['end', { sheet: 'Архив' }] as const) {
      history.execute('тест', [{ op: 'moveRowsByCondition', params: { conditions: [{ column: 'Флаг', op: 'eq', value: 'да' }], to } }]);
      history.undo();
    }
    expect(performance.now() - start).toBeLessThan(10_000);
    expect(wb.raw(0, 5, 3)).toBe('=B6*C6');
  }, 60_000);
});
