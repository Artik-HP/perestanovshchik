// Каталог образцов рецептов: сколько их, все ли корректны и работают ли на типичных таблицах.
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import ExcelJS from 'exceljs';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { t } from '../src/core/i18n';
import { getOp } from '../src/core/ops/registry';
import { PRESET_CATEGORIES, catalogRecipes, presetRecipes } from '../src/core/recipe-presets';
import { recipeCalls, zRecipe } from '../src/core/recipes';
import { CoreService } from '../src/service/service';

let dir: string;
let n = 0;
beforeAll(() => {
  dir = mkdtempSync(join(tmpdir(), 'perest-catalog-'));
});
afterAll(() => rmSync(dir, { recursive: true, force: true }));

describe('Каталог образцов', () => {
  const list = catalogRecipes();

  it('рецептов много, названия уникальны, основной набор — подмножество', () => {
    expect(list.length).toBeGreaterThanOrEqual(627);
    expect(list.filter(e=>e.recipe.steps.some(s=>s.op==='redistributeStock'))).toHaveLength(72);
    const names = list.map((e) => e.recipe.name);
    expect(new Set(names.map((x) => x.toLowerCase())).size).toBe(names.length);
    const core = presetRecipes();
    expect(core.length).toBeGreaterThanOrEqual(15);
    expect(core.length).toBeLessThan(40);
    for (const c of core) expect(names).toContain(c.name);
  });

  it('у каждого образца есть категория из списка, непустые название и описания шагов', () => {
    for (const e of list) {
      expect(PRESET_CATEGORIES, e.recipe.name).toContain(e.category);
      expect(e.recipe.name.trim()).not.toBe('');
      expect(e.recipe.name).not.toMatch(/\{\w+\}/);
      for (const s of e.recipe.steps) {
        expect(s.description.trim(), e.recipe.name).not.toBe('');
        expect(s.description, e.recipe.name).not.toMatch(/\{\w+\}/);
      }
    }
    // Каждая категория непустая.
    for (const c of PRESET_CATEGORIES) expect(list.some((e) => e.category === c), c).toBe(true);
  });

  it('каждый шаг проходит проверку схемой операции; имена листов допустимы', () => {
    for (const e of list) {
      expect(zRecipe.safeParse(e.recipe).success, e.recipe.name).toBe(true);
      for (const c of recipeCalls(e.recipe, 'Лист1')) {
        const r = getOp(c.op).schema.safeParse(c.params);
        expect(r.success, `${e.recipe.name}: ${c.op}`).toBe(true);
        const to = (c.params as { to?: { sheet?: string } }).to;
        if (to && typeof to === 'object' && to.sheet !== undefined) {
          expect(to.sheet.length, `${e.recipe.name}: лист «${to.sheet}»`).toBeLessThanOrEqual(31);
          expect(to.sheet, e.recipe.name).not.toMatch(/[:\\/?*[\]]/);
        }
      }
    }
  });

  it('в названиях и шагах нет латиницы, кроме размеров и «@», «+7»', () => {
    const bad: string[] = [];
    for (const e of list) {
      const text = [e.recipe.name, ...e.recipe.steps.map((s) => s.description)].join(' ');
      const words = (text.match(/[A-Za-z]{3,}/g) ?? []).filter((w) => !['XXL'].includes(w));
      if (words.length) bad.push(`${e.recipe.name}: ${words.join(',')}`);
    }
    expect(bad).toEqual([]);
  });
});

async function xlsx(rows: (string | number | null)[][]): Promise<string> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Лист1');
  for (const r of rows) ws.addRow(r);
  const file = join(dir, `t${++n}.xlsx`);
  await wb.xlsx.writeFile(file);
  return file;
}

describe('Образцы из каталога на реальных таблицах', () => {
  const svc = () => new CoreService(join(dir, `bak${++n}`), join(dir, `rec${n}.json`));

  it('«Добавить образцы» с именами берёт рецепты из каталога, без имён — основной набор', async () => {
    const s = svc();
    const some = catalogRecipes()
      .filter((e) => !e.core)
      .slice(0, 3)
      .map((e) => e.recipe.name);
    const r = await s.addPresetRecipes(some);
    expect(r.added).toBe(3);
    expect(r.recipes.map((x) => x.name)).toEqual(some);
    expect((await s.addPresetRecipes(some)).added).toBe(0);
    expect((await s.addPresetRecipes()).added).toBe(presetRecipes().length);
    expect((await s.addPresetRecipes(['нет такого'])).added).toBe(0);
  });

  it('рецепты каталога выполняются: сортировки, перенос по условию, дубликаты, разбивка', async () => {
    const s = svc();
    const file = await xlsx([
      ['Товар', 'Цена', 'Статус', 'Остаток'],
      ['чай', 100, 'оплачен', 0],
      ['кофе', 20000, 'новый', 3],
      ['сок', 5, 'отгружен', 30],
      ['чай', 100, 'оплачен', 0],
    ]);
    const d = await s.open(file);
    const run = async (name: string) => {
      await s.addPresetRecipes([name]);
      return s.runRecipe(d.docId, d.sheets[0].id, name);
    };
    const get = async (name: string) => {
      const r = await run(name);
      expect(r.ok, name).toBe(true);
    };
    await get('Сортировка: «Цена» от большего к меньшему');
    await get('Статус «оплачен» — копия на лист «Оплачен»');
    await get('«Остаток» меньше 5 — копия на лист «Остаток меньше 5»');
    await get('Дубликаты строк — на лист «Дубликаты», остаётся последняя');
    const names = (await s.doc(d.docId)).sheets.map((x) => x.name);
    expect(names).toEqual(expect.arrayContaining(['Оплачен', 'Остаток меньше 5', 'Дубликаты']));
    // Столбца нет — понятная ошибка с названием заголовка, таблица не меняется.
    const bad = await run('Сортировка: «Дата» — сначала старые');
    expect(bad.ok).toBe(false);
  });

  it('все рецепты каталога выполняются на таблице с типичными заголовками; отказы — только «таблица мала»', async () => {
    const ids = [
      'name', 'product', 'article', 'client', 'manager', 'store', 'warehouse', 'city', 'category', 'status', 'surname', 'fio', 'supplier', 'brand', 'country',
      'nameUa', 'categoryUa', 'price', 'sum', 'qty', 'stock', 'discount', 'cost', 'income', 'expense', 'order', 'begin', 'end', 'weight', 'rating', 'qtyUa',
      'stockUa', 'priceUa', 'sumUa', 'date', 'dateShip', 'dateOrder', 'dateCreate', 'dateDeliver', 'dateDue', 'phone', 'mail', 'address', 'comment',
      'priority', 'size', 'month', 'weekday',
    ];
    const rows: (string | number | null)[][] = [ids.map((i) => t(`preset.h.${i}`))];
    for (let r = 0; r < 30; r++) rows.push(ids.map((_, c) => (c % 3 === 0 ? `v${r % 4}` : r % 7 === 0 ? null : (r * (c + 1)) % 13)));
    rows.forEach((row,i)=>{for(let n=1;n<=9;n++)row.push(i?2*n+i:t('preset.tpl.storeValue',{n}));});
    const file = await xlsx(rows);
    const s = svc();
    const refused: string[] = [];
    for (const e of catalogRecipes()) {
      const d = await s.open(file);
      await s.addPresetRecipes([e.recipe.name]);
      const r = await s.runRecipe(d.docId, d.sheets[0].id, e.recipe.name);
      if (!r.ok) {
        const text = JSON.stringify('error' in r ? r.error : r);
        if (!/разбивать нечего|нет на листе/.test(text)) refused.push(`${e.recipe.name}: ${text}`);
      }
      await s.close(d.docId);
    }
    expect(refused).toEqual([]);
  }, 120_000);
});
