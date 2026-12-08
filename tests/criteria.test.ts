// Критерии приёмки, относящиеся к ядру (этап 1). Номера — как в ТЗ.
import { describe, expect, it } from 'vitest';
import { OpError } from '../src/core/errors';
import { TransactionError } from '../src/core/history';
import { book, formula, snapshot, styled, value } from './helpers';

const col10 = (v: (i: number) => number) => Array.from({ length: 9 }, (_, i) => v(i));

describe('Критерий 1: столбец C перед A', () => {
  it('=SUM(C2:C10) в D11 становится =SUM(A2:A10), значение то же', () => {
    const cells = [['A', 'B', 'C', 'D'], ...col10((i) => i).map((i) => [i, i * 10, i + 1, null]), [null, null, null, '=SUM(C2:C10)']];
    const { wb, h } = book({ Лист1: cells });
    const before = value(wb, 'Лист1', 'D11');
    h.execute('столбец C перед A', [{ op: 'moveColumns', params: { columns: ['C'], target: { before: 'A' } } }]);
    expect(formula(wb, 'Лист1', 'D11')).toBe('=SUM(A2:A10)');
    expect(value(wb, 'Лист1', 'D11')).toBe(before);
    expect(value(wb, 'Лист1', 'A1')).toBe('C');
  });
});

describe('Критерий 2: строка 5 на место строки 2', () => {
  it('ссылки на 2–4 указывают на 3–5, ссылка на 5 — на 2', () => {
    const { wb, h } = book({
      Лист1: [['h'], [2], [3], [4], [5]],
      Ссылки: [['=Лист1!A2', '=Лист1!A3', '=Лист1!A4', '=Лист1!A5']],
    });
    h.execute('', [{ op: 'moveRows', params: { rows: [5], target: { before: 2 } } }]);
    expect(formula(wb, 'Ссылки', 'A1')).toBe("='Лист1'!A3");
    expect(formula(wb, 'Ссылки', 'B1')).toBe("='Лист1'!A4");
    expect(formula(wb, 'Ссылки', 'C1')).toBe("='Лист1'!A5");
    expect(formula(wb, 'Ссылки', 'D1')).toBe("='Лист1'!A2");
    expect([2, 3, 4, 5].map((v) => value(wb, 'Ссылки', 'ABCD'[v - 2] + '1'))).toEqual([2, 3, 4, 5]);
  });
});

describe('Критерий 3: вырезать B2:C5 и вставить в F10', () => {
  it('=B2*2 на другом листе становится =F10*2', () => {
    const { wb, h } = book({
      Данные: [[null], [null, 7, 1], [null, 1, 1], [null, 1, 1], [null, 1, 1]],
      Отчёт: [['=Данные!B2*2']],
    });
    const r = h.execute('', [{ op: 'moveRange', params: { from: 'Данные!B2:C5', to: 'F10' } }]);
    expect(formula(wb, 'Отчёт', 'A1')).toBe("='Данные'!F10*2");
    expect(value(wb, 'Отчёт', 'A1')).toBe(14);
    expect(value(wb, 'Данные', 'B2')).toBe(null);
    expect(r.overwritten).toBe(0);
  });

  it('перенос на другой лист: формула внутри блока сохраняет ссылку на старый лист', () => {
    const { wb, h } = book({ A: [[5, '=A1+1', '=B1*10']], B: [[null]] });
    h.execute('', [{ op: 'moveRange', params: { from: 'A!B1:C1', to: 'B!D4' } }]);
    expect(formula(wb, 'B', 'D4')).toBe('=A!A1+1');
    expect(formula(wb, 'B', 'E4')).toBe('=D4*10');
    expect(value(wb, 'B', 'E4')).toBe(60);
  });
});

describe('Критерий 4 (ядро): объединённая ячейка A1:C1', () => {
  const merged = { Лист1: { merges: [{ r1: 0, c1: 0, r2: 0, c2: 2 }] } };
  const cells = [['Шапка', null, null, 'D'], [1, 2, 3, 4]];

  it('ручное перемещение → ошибка с тремя вариантами, данные не тронуты', () => {
    const { wb, h } = book({ Лист1: cells }, merged);
    const before = snapshot(wb);
    try {
      h.execute('', [{ op: 'moveColumns', params: { columns: ['B'], target: 'end' } }], { mergePolicy: 'ask' });
      expect.unreachable();
    } catch (e) {
      const err = (e as TransactionError).cause as OpError;
      expect(err.code).toBe('mergeSplit');
      expect(err.options?.map((o) => o.value)).toEqual(['unmerge', 'expand', 'cancel']);
    }
    expect(snapshot(wb)).toEqual(before);
  });

  it('команда → выделение расширяется, в отчёте пометка', () => {
    const { wb, h } = book({ Лист1: cells }, merged);
    const r = h.execute('', [{ op: 'moveColumns', params: { columns: ['B'], target: 'end' } }]);
    expect(r.notes.join()).toContain('A1:C1');
    expect(wb.hf.getSheetValues(wb.order[0])[1]).toEqual([4, 1, 2, 3]);
    expect(wb.meta.get(wb.order[0])!.merges).toEqual([{ r1: 0, c1: 1, r2: 0, c2: 3 }]);
  });
});

describe('Критерий 14 (ядро): транзакция', () => {
  it('шаг 3 с несуществующим столбцом → шаги 1–2 откатываются', () => {
    const { wb, h } = book({ Лист1: [['Имя', 'Цена', 'Кол'], ['a', 1, 2], ['b', 3, 4]] });
    const before = snapshot(wb);
    expect(() =>
      h.execute('', [
        { op: 'moveColumns', params: { columns: ['Цена'], target: 'end' } },
        { op: 'moveRows', params: { rows: [3], target: { before: 2 } } },
        { op: 'moveColumns', params: { columns: ['Скидка'], target: 'start' } },
      ]),
    ).toThrowError(/Скидка/);
    expect(snapshot(wb)).toEqual(before);
    expect(h.canUndo).toBe(false);
  });
});

describe('Критерий 15 (ядро): операции нет в каталоге', () => {
  it('вызов отклоняется, ничего не выполняется', () => {
    const { wb, h } = book({ Лист1: [[1, 2]] });
    const before = snapshot(wb);
    expect(() => h.execute('', [{ op: 'deleteEverything', params: {} }])).toThrowError(/нет в каталоге/);
    expect(snapshot(wb)).toEqual(before);
  });
});

describe('Критерий 16 (ядро): затёртые ячейки', () => {
  it('точное число затёртых непустых ячеек, Ctrl+Z их восстанавливает', () => {
    const { wb, h } = book({ Лист1: [[1, 2, null], [3, 4, null], [null, 'x', 'y'], [null, null, 'z']] });
    const before = snapshot(wb);
    const r = h.execute('', [{ op: 'moveRange', params: { from: 'A1:B2', to: 'B3' } }]);
    expect(r.overwritten).toBe(3); // B3, C3, C4; B4 был пуст
    expect(r.notes.at(-1)).toBe('Затёрто непустых ячеек: 3. Вернуть — Ctrl+Z');
    h.undo();
    expect(snapshot(wb)).toEqual(before);
  });
});

describe('Критерий 20 (ядро): два столбца «Цена»', () => {
  it('ошибка с вариантами, ничего не применено', () => {
    const { wb, h } = book({ Лист1: [['Цена', 'Кол', 'Цена'], [1, 2, 3]] });
    const before = snapshot(wb);
    try {
      h.execute('', [{ op: 'moveColumns', params: { columns: ['Цена'], target: 'end' } }]);
      expect.unreachable();
    } catch (e) {
      const err = (e as TransactionError).cause as OpError;
      expect(err.code).toBe('ambiguousColumn');
      expect(err.options?.map((o) => o.value)).toEqual(['A', 'C']);
    }
    expect(snapshot(wb)).toEqual(before);
  });
});

describe('Критерий 5: 50 перемещений, затем 50 × Ctrl+Z', () => {
  it('содержимое, формулы и оформление совпадают с исходными', () => {
    // Детерминированный генератор, чтобы падение воспроизводилось.
    let seed = 12345;
    const rnd = (n: number) => {
      seed = (seed * 1103515245 + 12345) % 2 ** 31;
      return seed % n;
    };
    const L = 'ABCDEF';
    const cells = [
      ['Имя', 'Цена', 'Кол', 'Сумма', 'Дата', 'Код'],
      ...Array.from({ length: 14 }, (_, i) => [`т${i}`, i * 3 + 1, (i * 7) % 5, `=B${i + 2}*C${i + 2}`, 46000 + i, `=A${i + 2}&"-"&F$1`]),
      [null, '=SUM(B2:B15)', '=MAX(C2:C15)', '=SUM(D2:D15)', null, null],
    ];
    const { wb, h } = book(
      { Данные: cells, Итоги: [['=Данные!B16', '=SUM(Данные!D2:D15)', '=Данные!A3']] },
      { Данные: { cells: styled([['B2', 'FFFF0000'], ['C5', 'FF00FF00'], ['A1', 'FF0000FF']]), merges: [{ r1: 17, c1: 0, r2: 17, c2: 1 }], colWidths: new Map([[1, 20]]) } },
    );
    const start = snapshot(wb);
    const gens: (() => { op: string; params: unknown })[] = [
      () => ({ op: 'moveColumns', params: { columns: [L[rnd(6)], L[rnd(6)]], target: rnd(2) ? 'end' : { before: L[rnd(6)] } } }),
      () => ({ op: 'moveRows', params: { rows: [{ from: 2 + rnd(5), to: 7 + rnd(5) }], target: { before: 2 + rnd(14) } } }),
      () => ({ op: 'moveRange', params: { from: `B${2 + rnd(10)}:C${12 + rnd(3)}`, to: `${rnd(2) ? 'Итоги!' : ''}H${1 + rnd(10)}` } }),
      () => ({ op: 'swapRanges', params: { a: `A${2 + rnd(3)}:B${5 + rnd(1)}`, b: `D${8 + rnd(3)}:E${11 + rnd(1)}` } }),
      () => ({ op: 'sortRows', params: { keys: [{ column: ['Цена', 'Кол', 'Имя'][rnd(3)], descending: rnd(2) === 1 }] } }),
      () => ({ op: 'reorderColumns', params: rnd(3) === 0 ? { preset: 'reverse' } : { order: [L[rnd(6)], L[rnd(6)], L[rnd(6)]] } }),
      () => ({ op: 'transpose', params: { range: `C${3 + rnd(5)}:D${4 + rnd(5)}`, to: `J${1 + rnd(5)}` } }),
      () => ({ op: 'copyRange', params: { from: `A2:D${3 + rnd(4)}`, to: `K${2 + rnd(9)}` } }),
      () => ({ op: 'moveSheet', params: { sheet: rnd(2) ? 'Итоги' : 'Данные', position: 1 + rnd(2) } }),
    ];
    const states: ReturnType<typeof snapshot>[] = [];
    let ok = 0;
    let attempts = 0;
    while (ok < 50 && attempts < 1000) {
      attempts++;
      const call = gens[rnd(gens.length)]();
      try {
        h.execute('', [call]);
        ok++;
        states.push(snapshot(wb));
      } catch (e) {
        if (!(e instanceof TransactionError)) throw e;
      }
    }
    expect(ok).toBe(50);
    const end = snapshot(wb);
    for (let i = 0; i < 50; i++) h.undo();
    expect(snapshot(wb)).toEqual(start);
    // И обратно: 50 × Ctrl+Y возвращает к финальному состоянию.
    for (let i = 0; i < 50; i++) h.redo();
    expect(snapshot(wb)).toEqual(end);
  });
});
