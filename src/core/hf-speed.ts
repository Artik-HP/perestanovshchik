// Ускорение HyperFormula 3.5.0 на пакетах из тысяч мелких действий (перенос разбросанных строк).
// Без него время растёт как квадрат числа строк: библиотека на каждой ячейке заново делает работу,
// у которой заведомо нет результата. Здесь пропускаются только такие проходы:
//  1. очистка журнала «Повторить», когда он уже пуст, — для этого просматривался весь пакет отмены;
//  2. поиск формул массива при вставке, удалении и переносе строк, когда в книге их ни разу не было, —
//     для этого обходились все ячейки книги.
// Если после обновления библиотеки её устройство изменится, всё просто работает с прежней скоростью,
// а tests/hf-speed.test.ts сообщит, что ускорение перестало действовать.
import type { HyperFormula } from 'hyperformula';

interface Internals {
  _crudOperations?: { undoRedo?: { redoStack?: unknown[]; clearRedoStack?: () => void } };
  _dependencyGraph?: {
    arrayFormulaNodes?: () => Iterable<unknown>;
    graph?: { addNodeIfNotExists?: (node: object) => unknown };
  };
}

/** Возвращает, какие из двух ускорений удалось включить. */
export function speedUp(hf: HyperFormula): { redo: boolean; arrays: boolean } {
  const { _crudOperations: crud, _dependencyGraph: deps } = hf as unknown as Internals;
  const done = { redo: false, arrays: false };

  const log = crud?.undoRedo;
  const clear = log?.clearRedoStack;
  if (log && typeof clear === 'function' && Array.isArray(log.redoStack)) {
    log.clearRedoStack = () => {
      if (log.redoStack!.length > 0) clear.call(log);
    };
    done.redo = true;
  }

  const graph = deps?.graph;
  const nodes = deps?.arrayFormulaNodes;
  const add = graph?.addNodeIfNotExists;
  if (deps && graph && typeof nodes === 'function' && typeof add === 'function') {
    // Однажды увидев формулу массива, больше не пропускаем ничего — даже если её потом убрали.
    let arrays = false;
    for (const _ of nodes.call(deps)) {
      arrays = true;
      break;
    }
    graph.addNodeIfNotExists = (node) => {
      if ('array' in node) arrays = true; // поле «array» есть только у вершины формулы массива
      return add.call(graph, node);
    };
    deps.arrayFormulaNodes = () => (arrays ? nodes.call(deps) : []);
    done.arrays = true;
  }
  return done;
}
