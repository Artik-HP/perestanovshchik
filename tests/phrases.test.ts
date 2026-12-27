// «Мои слова и команды»: раскрытие фраз и вся цепочка в сервисе на учебном файле.
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { checkPhrase, expandPhrases, teaching, zPhrase } from '../src/core/phrases';
import { CoreService } from '../src/service/service';

const P = (phrase: string, command: string, kind: 'command' | 'word' = 'command') => zPhrase.parse({ phrase, command, kind });
const text = (s: string, list: ReturnType<typeof P>[]) => expandPhrases(s, list).parts.map((x) => ('text' in x ? x.text : x.steps));

describe('Раскрытие своих фраз', () => {
  it('фраза целиком, в составной команде, в другом падеже', () => {
    const list = [P('закрой день', 'строки где Остаток = 0 на лист Архив')];
    expect(text('Закрой день!', list)).toEqual(['строки где Остаток = 0 на лист Архив']);
    expect(text('закрой день, затем Цена в конец', list)).toEqual(['строки где Остаток = 0 на лист Архив; Цена в конец']);
    expect(expandPhrases('закрой ночь', list).used).toBe(false);
  });

  it('место {…} забирает несколько слов, точная фраза важнее', () => {
    const list = [P('убери {что} в архив', 'строки где Товар = {что} на лист Архив'), P('убери всё в архив', 'лист Склад в конец')];
    expect(text('убери чай зелёный в архив', list)).toEqual(['строки где Товар = чай зелёный на лист Архив']);
    expect(text('убери всё в архив', list)).toEqual(['лист Склад в конец']);
  });

  it('слово заменяется внутри команды, но не в кавычках и не дважды', () => {
    const list = [P('закупка', 'Цена закупки', 'word')];
    expect(text('закупку в конец', list)).toEqual(['Цена закупки в конец']);
    expect(text('Цена закупки в конец', list)).toEqual(['Цена закупки в конец']);
    expect(text('«закупка» в конец', list)).toEqual(['«закупка» в конец']);
  });

  it('фраза через фразу работает, по кругу — понятная ошибка', () => {
    expect(text('а', [P('а', 'бэ'), P('бэ', 'Цена в конец')])).toEqual(['Цена в конец']);
    expect(() => expandPhrases('раз', [P('раз', 'два'), P('два', 'раз')])).toThrow();
  });

  it('негодные записи не сохраняются', () => {
    for (const p of [P('{что}', 'x'), P('фраза', ''), P('убери {а}', 'строку {б} в конец'), P('{а} и {а}', '{а}'), P('слово {а}', 'x', 'word')])
      expect(() => checkPhrase(p), p.phrase).toThrow();
  });

  it('«запомни» и «забудь»', () => {
    expect(teaching('запомни: закрой день = строки где Остаток = 0 в конец')).toEqual({
      action: 'learn', phrase: { phrase: 'закрой день', kind: 'command', command: 'строки где Остаток = 0 в конец' },
    });
    expect(teaching('запомни слово закупка это Цена закупки')).toMatchObject({ phrase: { phrase: 'закупка', kind: 'word', command: 'Цена закупки' } });
    expect(teaching('забудь закрой день')).toEqual({ action: 'forget', phrase: 'закрой день' });
    expect(teaching('Цена в конец')).toBeNull();
  });
});

describe('Свои слова на учебном файле — примеры из инструкции', () => {
  let dir = '';
  let file = '';
  beforeAll(async () => {
    dir = await mkdtemp(join(tmpdir(), 'perest-phr-'));
    file = join(dir, 'phrases.json');
  });
  afterAll(() => rm(dir, { recursive: true, force: true }));
  const service = (phrases = file) => new CoreService(join(dir, 'backup'), join(dir, 'recipes.json'), false, phrases);
  const demo = resolve('resources/demo/Демо.xlsx');

  it('научить, выполнить, отменить; фразы живут после перезапуска', async () => {
    const s = service();
    const d = await s.open(demo);
    const sheet = d.sheets[0].id;
    const say = (t: string) => s.command(d.docId, { sheet, text: t });
    const sheets = async () => (await s.doc(d.docId)).sheets.map((x) => x.name);
    for (const t of [
      'запомни: убери оплаченные = строки где Статус = оплачен на лист Архив',
      'запомни слово деньги = Сумма',
      'запомни: заказы {кто} отдельно = строки где Клиент = {кто} на лист {кто}',
    ])
      expect(await say(t), t).toMatchObject({ ok: false, kind: 'info' });

    expect(await say('убери оплаченные')).toMatchObject({ ok: true, by: 'phrase' });
    expect(await sheets()).toContain('Архив');
    await s.undo(d.docId);
    expect(await sheets()).toEqual(['Заказы', 'Итоги', 'Склад']);

    expect(await say('деньги в начало')).toMatchObject({ ok: true, by: 'phrase' });
    expect((await s.completions(d.docId, sheet)).columns[0]).toBe('Сумма');
    await s.undo(d.docId);

    expect(await say('заказы Альфа отдельно')).toMatchObject({ ok: true });
    expect(await sheets()).toContain('Альфа');
    await s.undo(d.docId);

    expect(await say('убери оплаченные, затем отсортируй по Дате')).toMatchObject({ ok: true });
    await s.undo(d.docId);
    expect((await s.doc(d.docId)).canUndo).toBe(false);

    const again = service();
    expect((await again.listPhrases()).map((p) => p.phrase).sort()).toEqual(['деньги', 'заказы {кто} отдельно', 'убери оплаченные']);
    await say('забудь убери оплаченные');
    expect((await s.listPhrases()).map((p) => p.phrase)).not.toContain('убери оплаченные');
    expect(await say('забудь убери оплаченные')).toMatchObject({ ok: false, kind: 'error' });
  });

  it('шаги, выученные у ИИ, выполняются без ИИ и одним действием', async () => {
    const s = service(join(dir, 'learned.json'));
    const d = await s.open(demo);
    await s.savePhrase({
      phrase: 'наведи порядок', kind: 'command', command: '',
      steps: [
        { op: 'moveColumns', params: { columns: ['Сумма'], target: 'start' }, description: '' },
        { op: 'sortRows', params: { keys: [{ column: 'Дата' }] }, description: '' },
      ],
    });
    const r = await s.command(d.docId, { sheet: d.sheets[0].id, text: 'наведи порядок; Клиент в конец' });
    expect(r).toMatchObject({ ok: true, by: 'phrase' });
    const cols = (await s.completions(d.docId, d.sheets[0].id)).columns;
    expect([cols[0], cols.at(-1)]).toEqual(['Сумма', 'Клиент']);
    await s.undo(d.docId);
    expect((await s.doc(d.docId)).canUndo).toBe(false);
  });

  it('действия программы и непонятое', async () => {
    const s = service(join(dir, 'ui.json'));
    const d = await s.open(demo);
    const say = (t: string) => s.command(d.docId, { sheet: d.sheets[0].id, text: t });
    await say('запомни: фиксируй = сохрани');
    expect(await say('фиксируй')).toEqual({ ok: false, kind: 'ui', cmd: 'save' });
    await say('запомни слово навар = Сумма');
    // ИИ получит уже понятное слово, а не «навар».
    expect(await say('покрасивее расставь навар')).toMatchObject({ ok: false, kind: 'unknown', text: expect.stringContaining('Сумма') });
  });

  it('повреждённый файл слов не мешает командам и не перезаписывается', async () => {
    const bad = join(dir, 'bad.json');
    await writeFile(bad, '{oops');
    const s = service(bad);
    const d = await s.open(demo);
    expect(await s.command(d.docId, { sheet: d.sheets[0].id, text: 'Сумма в начало' })).toMatchObject({ ok: true });
    await expect(s.savePhrase({ phrase: 'а б', kind: 'command', command: 'Цена в конец' })).rejects.toThrow();
    expect(await readFile(bad, 'utf-8')).toBe('{oops');
  });
});
