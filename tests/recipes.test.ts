// Команды через сервис, рецепты (критерий 8) и уточняющий вопрос (критерий 20).
import { mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import ExcelJS from 'exceljs';
import { beforeEach, describe, expect, it } from 'vitest';
import { replaceColumn } from '../src/core/commands';
import { CoreService } from '../src/service/service';
import type { CommandResult, DocInfo, RecipeDTO } from '../src/service/types';

const dir = mkdtempSync(join(tmpdir(), 'perest-recipes-'));
let n = 0;

async function xlsx(rows: unknown[][], sheet = 'Лист1'): Promise<string> {
  const b = new ExcelJS.Workbook();
  b.addWorksheet(sheet).addRows(rows);
  const path = join(dir, `ф${++n}.xlsx`);
  await b.xlsx.writeFile(path);
  return path;
}

let svc: CoreService;
const cells = (svc: CoreService, d: DocInfo) => {
  const wb = (svc as unknown as { docs: Map<string, { wb: import('../src/core/workbook').Workbook }> }).docs.get(d.docId)!.wb;
  return wb.hf.getSheetSerialized(wb.order[0]).map((r) => r.map((v) => (v === '' || v === undefined ? null : v)));
};
const ok = (r: CommandResult) => {
  if (!r.ok) throw new Error(JSON.stringify(r));
  return r;
};

beforeEach(() => {
  svc = new CoreService(join(dir, `bak${++n}`), join(dir, `recipes${n}.json`));
});

it('одновременная запись двух рецептов сохраняет оба', async () => {
  const steps = [{ op: 'reverseRows', params: {}, description: '' }];
  await Promise.all(['Первый', 'Второй'].map((name) => svc.saveRecipe({ name, created: '', steps })));
  expect((await svc.listRecipes()).map((entry) => entry.name)).toEqual(['Первый', 'Второй']);
});

it('повреждённое хранилище сохраняется для восстановления', async () => {
  const path = join(dir, 'damaged.json');
  writeFileSync(path, '[{"name":"Недописанный рецепт"');
  const service = new CoreService(join(dir, 'bak'), path, true);
  await expect(service.addPresetRecipes()).rejects.toMatchObject({ code: 'recipeStoreRead' });
  expect(readFileSync(path, 'utf8')).toBe('[{"name":"Недописанный рецепт"');
});

describe('Команды через сервис', () => {
  it('встроенная команда выполняется сразу, одна запись в истории, Ctrl+Z откатывает всё', async () => {
    const d = await svc.open(await xlsx([['Товар', 'Цена', 'Кол-во'], ['чай', 1, 2], ['кофе', 3, 4]]));
    const before = cells(svc, d);
    const r = ok(await svc.command(d.docId, { sheet: d.sheets[0].id, text: 'Цена в конец, затем отсортируй по Товару' }));
    expect(r.by).toBe('builtin');
    expect(r.report.steps).toHaveLength(2);
    expect(cells(svc, d)).toEqual([['Товар', 'Кол-во', 'Цена'], ['кофе', 4, 3], ['чай', 2, 1]]);
    expect((await svc.history(d.docId)).items).toHaveLength(1);
    await svc.undo(d.docId);
    expect(cells(svc, d)).toEqual(before);
  });

  it('непонятая команда — ближайший пример и ничего не меняется', async () => {
    const d = await svc.open(await xlsx([['Товар', 'Остаток'], ['чай', 0]]));
    const r = await svc.command(d.docId, { sheet: d.sheets[0].id, text: 'убери в архив строки с нулевым остатком' });
    expect(r).toMatchObject({ ok: false, kind: 'unknown' });
    expect(r.ok === false && 'message' in r && r.message).toMatch(/Пример похожей команды/);
    expect((await svc.doc(d.docId)).canUndo).toBe(false);
  });

  it('«показывать план»: шаги без изменений', async () => {
    const d = await svc.open(await xlsx([['Товар', 'Цена'], ['чай', 1]]));
    const r = await svc.command(d.docId, { sheet: d.sheets[0].id, text: 'столбец B перед A', plan: true });
    expect(r).toMatchObject({ ok: false, kind: 'plan' });
    expect(cells(svc, d)[0]).toEqual(['Товар', 'Цена']);
  });

  it('ошибка на втором шаге — первый тоже не применён (транзакция)', async () => {
    const d = await svc.open(await xlsx([['Товар', 'Цена'], ['чай', 1]]));
    const r = await svc.command(d.docId, { sheet: d.sheets[0].id, text: 'Цена в начало, затем Скидка в конец' });
    expect(r).toMatchObject({ ok: false, kind: 'error' });
    expect(r.ok === false && 'error' in r && r.error.message).toMatch(/Скидка/);
    expect(cells(svc, d)[0]).toEqual(['Товар', 'Цена']);
  });
});

describe('Критерий 20: неоднозначная команда — один уточняющий вопрос', () => {
  it('два столбца «Цена»: варианты-кнопки, до ответа ничего не применено, после — выполняется', async () => {
    const d = await svc.open(await xlsx([['Товар', 'Цена', 'Склад', 'Цена'], ['чай', 1, 'А', 2]]));
    const r = await svc.command(d.docId, { sheet: d.sheets[0].id, text: 'Цена в начало' });
    if (r.ok || r.kind !== 'error') throw new Error('нужна ошибка');
    expect(r.error.code).toBe('ambiguousColumn');
    expect(r.error.options!.map((o) => o.value)).toEqual(['B', 'D']);
    expect((await svc.doc(d.docId)).canUndo).toBe(false);
    // Пользователь выбрал D — команда выполняется сразу.
    const calls = replaceColumn(r.calls!, String(r.error.params!.name), 'D');
    const e = await svc.execute(d.docId, { label: 'Цена в начало', calls, mergePolicy: 'expand', askOverwrite: false });
    expect(e.ok).toBe(true);
    expect(cells(svc, d)[1]).toEqual([2, 'чай', 1, 'А']);
  });

  it('похожий столбец («Цена опт» вместо «Цена»): вопрос с вариантом', async () => {
    const d = await svc.open(await xlsx([['Товар', 'Цена опт'], ['чай', 1]]));
    const r = await svc.command(d.docId, { sheet: d.sheets[0].id, text: 'Цена в начало' });
    expect(r).toMatchObject({ ok: false, kind: 'error', error: { code: 'columnNotFoundSimilar', options: [{ value: 'B' }] } });
  });
});

describe('Критерий 8: рецепт с файла А работает на файле Б с другим порядком столбцов', () => {
  it('столбцы в рецепте — по названиям, а не по буквам', async () => {
    const a = await svc.open(await xlsx([['Дата', 'Товар', 'Цена', 'Кол-во'], [3, 'чай', 10, 1], [1, 'кофе', 20, 2]]));
    // Действие «как мышью»: интерфейс ссылается строгой буквой «#C».
    const r1 = await svc.execute(a.docId, {
      label: '',
      calls: [{ op: 'moveColumns', params: { sheet: 'Лист1', columns: ['#C'], target: { before: '#A' } } }],
      mergePolicy: 'expand',
      askOverwrite: false,
    });
    const r2 = ok(await svc.command(a.docId, { sheet: a.sheets[0].id, text: 'отсортируй по Дате' }));
    if (!r1.ok) throw new Error();
    const steps = [...r1.report.recipe, ...r2.report.recipe].map((c, i) => ({ ...c, description: [...r1.report.steps, ...r2.report.steps][i] }));
    expect(steps[0].params).toEqual({ columns: ['Цена'], target: { before: 'Дата' } });
    await svc.saveRecipe({ name: 'Цена вперёд', created: '', steps });

    // Файл Б: те же заголовки, другой порядок, другой лист.
    const b = await svc.open(await xlsx([['Товар', 'Кол-во', 'Дата', 'Цена'], ['сок', 5, 2, 30], ['хлеб', 6, 1, 40]], 'Продажи'));
    ok(await svc.command(b.docId, { sheet: b.sheets[0].id, text: 'выполни рецепт цена вперёд' }));
    expect(cells(svc, b)).toEqual([
      ['Товар', 'Кол-во', 'Цена', 'Дата'],
      ['хлеб', 6, 40, 1],
      ['сок', 5, 30, 2],
    ]);
  });

  it('нужного заголовка нет — понятно, какого именно, и ничего не меняется', async () => {
    await svc.saveRecipe({ name: 'Р', created: '', steps: [{ op: 'moveColumns', params: { columns: ['Скидка'], target: 'start' }, description: '' }] });
    const d = await svc.open(await xlsx([['Товар', 'Цена'], ['чай', 1]]));
    const r = await svc.runRecipe(d.docId, d.sheets[0].id, 'Р');
    expect(r.ok === false && 'error' in r && r.error.message).toMatch(/«Скидка»/);
    expect((await svc.doc(d.docId)).canUndo).toBe(false);
  });

  it('хранение, экспорт и импорт рецептов', async () => {
    const rec: RecipeDTO = { name: 'Сортировка', created: '2026-01-01', steps: [{ op: 'sortRows', params: { keys: [{ column: 'Дата' }] }, description: 'по дате' }] };
    await svc.saveRecipe(rec);
    const file = join(dir, 'рецепты.json');
    await svc.exportRecipes(file, ['Сортировка']);
    expect(JSON.parse(readFileSync(file, 'utf-8'))[0].name).toBe('Сортировка');
    const r = await svc.importRecipes(file);
    expect(r.added).toBe(1);
    expect(r.recipes.map((x) => x.name)).toEqual(['Сортировка', 'Сортировка (2)']);
    // Новый экземпляр сервиса читает рецепты с диска.
    const again = new CoreService(join(dir, 'bak-x'), join(dir, `recipes${n}.json`));
    expect((await again.listRecipes()).map((x) => x.name)).toEqual(['Сортировка', 'Сортировка (2)']);
    await expect(svc.importRecipes(join(dir, 'нет.json'))).rejects.toThrow(/Не удалось открыть файл/);
  });
});

describe('Рецепты-образцы', () => {
  it('каждый шаг каждого образца проходит проверку схемой операции', async () => {
    const { presetRecipes } = await import('../src/core/recipe-presets');
    const { getOp } = await import('../src/core/ops/registry');
    const { recipeCalls, zRecipe } = await import('../src/core/recipes');
    const list = presetRecipes();
    expect(list.length).toBeGreaterThanOrEqual(12);
    expect(new Set(list.map((r) => r.name)).size).toBe(list.length);
    for (const r of list) {
      expect(zRecipe.safeParse(r).success).toBe(true);
      for (const c of recipeCalls(r, 'Лист1')) expect(getOp(c.op).schema.safeParse(c.params).success, `${r.name}: ${c.op}`).toBe(true);
    }
  });

  it('первый запуск — образцы появляются; «Добавить образцы» не дублирует и не трогает свои', async () => {
    const file = join(dir, `seed${++n}.json`);
    const s = new CoreService(join(dir, `bak${n}`), file, true);
    const first = await s.listRecipes();
    expect(first.length).toBeGreaterThanOrEqual(12);
    expect(JSON.parse(readFileSync(file, 'utf-8'))).toHaveLength(first.length);
    await s.deleteRecipe(first[0].name);
    await s.saveRecipe({ name: 'Мой', created: '', steps: [{ op: 'reverseRows', params: {}, description: '' }] });
    const r = await s.addPresetRecipes();
    expect(r.added).toBe(1);
    expect(r.recipes.map((x) => x.name)).toContain('Мой');
    expect((await s.addPresetRecipes()).added).toBe(0);
    // Без флага (как в тестах) — пустой список.
    expect(await new CoreService(join(dir, 'bak-y'), join(dir, `none${n}.json`)).listRecipes()).toEqual([]);
  });

  it('образцы работают на типичной таблице: «Дата» первой, новые сверху; оплаченные на лист', async () => {
    const s = new CoreService(join(dir, `bak${++n}`), join(dir, `seed${n}.json`), true);
    const d = await s.open(await xlsx([['Товар', 'Сумма', 'Статус', 'Дата'], ['чай', 100, 'оплачен', 1], ['кофе', 20000, 'новый', 3], ['сок', 5, 'Оплачен', 2]]));
    ok(await s.command(d.docId, { sheet: d.sheets[0].id, text: 'выполни рецепт «Дата» первой, сначала новые' }));
    expect(cells(s, d)).toEqual([
      ['Дата', 'Товар', 'Сумма', 'Статус'],
      [3, 'кофе', 20000, 'новый'],
      [2, 'сок', 5, 'Оплачен'],
      [1, 'чай', 100, 'оплачен'],
    ]);
    const r = ok(await s.runRecipe(d.docId, d.sheets[0].id, 'Оплаченные — на лист «Оплачено»'));
    expect(r.report.steps[0]).toMatch(/2 шт/);
    ok(await s.runRecipe(d.docId, d.sheets[0].id, 'Копия крупных сумм на лист «Крупные»'));
    expect((await s.doc(d.docId)).sheets.map((x) => x.name)).toEqual(['Лист1', 'Оплачено', 'Крупные']);
    // На таблице без «Остаток» — понятная ошибка с названием заголовка.
    const bad = await s.runRecipe(d.docId, d.sheets[0].id, 'Нулевой остаток — в «Архив»');
    expect(bad.ok === false && 'error' in bad && bad.error.message).toMatch(/«Остаток»/);
  });

  it('новые команды через сервис: выделенное и размер листа', async () => {
    const d = await svc.open(await xlsx([['Товар', 'Цена'], ['а', 1], ['б', 2], ['в', 3]]));
    ok(await svc.command(d.docId, { sheet: d.sheets[0].id, text: 'выделенные строки в конец', selection: { r1: 1, c1: 0, r2: 1, c2: 1 } }));
    ok(await svc.command(d.docId, { sheet: d.sheets[0].id, text: 'последнюю строку в начало' }));
    expect(cells(svc, d).map((r) => r[0])).toEqual(['Товар', 'а', 'б', 'в']);
  });
});
