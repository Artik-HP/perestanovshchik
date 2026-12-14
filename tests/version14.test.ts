import { describe, it, expect, afterAll } from 'vitest';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import ExcelJS from 'exceljs';
import { book,value,snapshot } from './helpers';
import { CoreService } from '../src/service/service';
import { distribute } from '../src/core/ops/stock';
import { readXlsx, writeXlsx } from '../src/core/io/xlsx';
import { shopAction } from '../src/core/shop-commands';
import { parseCommand } from '../src/core/commands';
import { cellKey } from '../src/core/address';
import { t } from '../src/core/i18n';

import { matchedRows } from '../src/core/ops/condition';
import { compileLogic,compilePattern } from '../src/core/criteria';
import { convertValue } from '../src/core/io/csv';
import { readSourceTable,planKeyTransfer } from '../src/core/ops/keys';

const dir=mkdtempSync(join(tmpdir(),'perest14-'));
afterAll(()=>rmSync(dir,{recursive:true,force:true}));
const stock={mode:'fixed' as const, amount:5,reserve:0,precision:0};
const headers=['Артикул','Остаток','Товар','Цена','Размер','Цвет','Штрихкод','Приход','Продажа','Поставщик'];
const ctx={sheet:'Т9',sheets:['Т1','Т9','Т8','Замовлення','Переміщення'],headers,selection:{r1:1,c1:1,r2:2,c2:2}};
const route=(text:string)=>shopAction(text,{...ctx,docs:[{id:'book',current:true,name:'Склады.xlsx',sheets:ctx.sheets.map(name=>({name,headers,cols:headers.length,rows:10}))}]})??parseCommand(text,ctx);
describe('Примеры раздела 10.2',()=>{
  it.each([
    ['Перенеси товары с Т1 в Т9 туда, где пусто.',{kind:'calls',calls:[{op:'transferByKey',params:{sheet:'Т9',from:'Т1',move:true}}]}],
    ['Перекинь всё с первого магазина в девятый, где нет остатков.',{action:'transfer',params:{fill:'emptyOrZero',targetFilter:{join:'or'}}}],
    ['Заполни пустые ячейки Т9 из Т1 по артикулу.',{action:'transfer',params:{key:'Артикул',from:{sheet:'Т1'},move:false}}],
    ['Перенеси только те товары, которых нет в Т9.',{action:'transferByKey',preset:{onlyMissing:true}}],
    ['Скопируй цены из Т1 в Т9, но формулы не трогай.',{action:'transfer',params:{keepFormulas:true,columns:['Цена']}}],
    ['Перекинь по 5 штук каждого товара с Т1 в Т9.',{action:'transfer',params:{stock:{mode:'fixed',amount:5}}}],
    ['Перенеси остатки с Т1 в Т9, оставь на Т1 минимум 3 штуки.',{action:'transfer',params:{stock:{mode:'surplus',reserve:3}}}],
    ['Если на Т9 меньше двух штук, пополни до пяти с Т1.',{action:'transfer',params:{stock:{mode:'topUp',below:2,amount:5}}}],
    ['Перенеси только товары, которых на Т1 больше десяти.',{action:'transferByKey',preset:{sourceFilter:{conditions:[{op:'gt',value:10}]}}}],
    ['Перенеси все товары категории Обувь, кроме красных.',{action:'transferByKey',preset:{sourceFilter:{conditions:[{value:'обувь'},{value:'красный',op:'ne'}]}}}],
    ['Заполни пустые цены по совпадающим штрихкодам.',{action:'transferByKey',preset:{key:'Штрихкод'}}],
    ['Сопоставь товары по артикулу, размеру и цвету.',{action:'reconcile',preset:{key:['Артикул','Размер','Цвет']}}],
    ['Сравни магазины Т1 и Т9.',{action:'reconcile',filter:'different'}],
    ['Покажи, каких товаров нет в Т9.',{action:'reconcile',filter:'missing'}],
    ['Покажи, где отличаются остатки.',{action:'reconcile',filter:'quantity'}],
    ['Сделай новый лист с товарами, которые не удалось перенести.',{action:'unmatched'}],
    ['Разложи товары по отдельным листам по поставщикам.',{action:'op',call:{op:'splitByColumn',params:{column:'Поставщик'}}}],
    ['Собери товары из всех открытых файлов в одну таблицу.',{action:'union'}],
    ['Убери дубликаты на отдельный лист, оставь последние записи.',{action:'op',call:{op:'moveDuplicates',params:{keep:'last'}}}],
    ['Поменяй местами приход и продажу.',{action:'op',call:{params:{order:[...headers.slice(0,7),'Продажа','Приход','Поставщик']}}}],
    ['Перенеси всё выделенное в первую свободную строку.',{action:'op',call:{params:{destination:'row',ranges:['B2:C3']}}}],
    ['Поставь сначала артикул, потом название, потом цену.',{action:'op',call:{params:{order:['Артикул','Товар','Цена','#B','#E','#F','#G','#H','#I','#J']}}}],
    ['Перенеси данные с листа Замовлення на лист Переміщення.',{kind:'calls',calls:[{op:'transferByKey',params:{from:'Замовлення',sheet:'Переміщення'}}]}],
    ['Перенеси только числовые значения, оформление оставь.',{action:'selective'}],
    ['Повтори предыдущую команду для другого магазина.',{action:'again'}],
    ['Сделай отчёт по последнему переносу.',{action:'lastReport'}],
    ['Перенеси товари з Т1 в Т9, де порожні клітинки.',{action:'transfer',params:{move:true,fill:'empty'}}],
    ['Заповни залишки за артикулом.',{action:'transferByKey',preset:{key:'Артикул'}}],
    ['Перемісти тільки ті товари, яких немає в іншому магазині.',{action:'transferByKey',preset:{onlyMissing:true,move:true}}],
  ] as const)('%s',(text,expected)=>expect(route(text)).toMatchObject(expected));
});
it('количества в минимальных единицах, резерв, уровень, нечётное деление и некорректная точность',()=>{
  expect(distribute(20,3,stock,'a')).toEqual({after:15,received:8,amount:5});
  expect(distribute(2.25,0.2,{...stock,amount:0.15,precision:2},'a')).toEqual({after:2.1,received:0.35,amount:0.15});
  expect(distribute(20,3,{...stock,mode:'surplus',reserve:3},'a').after).toBe(3);
  expect(distribute(20,3,{...stock,mode:'topUp',below:2},'a').amount).toBe(0);
  expect(distribute(20,3,{...stock,mode:'balance'},'a').received).toBe(11);
  expect(()=>distribute(3,2,stock,'a')).toThrow();
  expect(()=>distribute(20.7,2,stock,'a')).toThrow();
});
it('приоритет столбцов, откат при нехватке и отмена',()=>{
  const {wb,h}=book({Лист:[['Т1','Т2','Т9'],[20,3,0],[8,0,0]]});
  const before=snapshot(wb);
  const params={from:'Т1',targets:['Т2','Т9'],stock};
  expect(()=>h.execute('',[{op:'redistributeStock',params}])).toThrow();
  expect(snapshot(wb)).toEqual(before);
  h.execute('',[{op:'redistributeStock',params:{...params,stock:{...stock,amount:4}}}]);
  expect(wb.hf.getSheetValues(0)[1]).toEqual([12,7,4]);
  h.undo();expect(snapshot(wb)).toEqual(before);
});
it('фильтр числа, скрытые строки, сохранение стиля и цикл трёх блоков',async()=>{
  const {wb,h}=book({Лист:[[1,2,3],[4,5,6],[7,8,9]]});
  const m=wb.meta.get(0)!;
  m.hiddenRows=new Set([1]);
  m.cells.set(cellKey(0,1),{style:{numFmt:'dd.mm.yyyy'}});
  m.cells.set(cellKey(0,4),{style:{numFmt:'0.00'}});
  const before=snapshot(wb);
  h.execute('',[{op:'selectiveMove',params:{ranges:['A1:B2','C3'],kind:'number',to:'E1',visible:true,keepStyle:true}}]);
  expect(value(wb,'Лист','E1')).toBe(1);expect(value(wb,'Лист','G3')).toBe(9);
  expect(value(wb,'Лист','B1')).toBe(2);expect(value(wb,'Лист','A2')).toBe(4);
  expect(wb.meta.get(0)?.cells.get(cellKey(0,4))?.style?.numFmt).toBe('0.00');
  h.undo();expect(snapshot(wb)).toEqual(before);
  h.execute('',[{op:'selectiveMove',params:{ranges:['A1','B1','C1'],destination:'cycle'}}]);
  expect(wb.hf.getSheetValues(0)[0]).toEqual([3,1,2]);
  expect((await readXlsx(await writeXlsx(wb))).wb.meta.get(0)?.hiddenRows?.has(1)).toBe(true);
});
it('ведущие нули, длинные идентификаторы и ошибочные даты в CSV остаются текстом',()=>{
  for(const s of ['00123','10000000000000001','31.02.2026']) expect(convertValue(s,';').value).toBe("'"+s);
});
it('маски, классы, повторения и выражения без выполнения кода',()=>{
  expect(compilePattern('К?ф*',true)('кофе')).toBe(true);
  expect(compilePattern('^[А-Я]+-\\d+$',false)('ЮЛ-123')).toBe(true);
  expect(compilePattern('^[А-Я]+-\\d+$',false)('ЮЛ-123?')).toBe(false);
  expect(()=>compilePattern('(a+)+',false)).toThrow();
  expect(compileLogic('(1 И 2) ИЛИ (3 И НЕ 4)',4)([true,false,true,false])).toBe(true);
  expect(()=>compileLogic('2 ИЛИ 4',3)).toThrow();
});
it('новые условия для строк',()=>{
  const {wb}=book({Лист:[['Код','Значение'],['А',1],['Б','=1+2'],['А','=1/0'],['В','В']]});
  const rows=(op:import('../src/shared/conditions').CondOp,column='Код',value?:string)=>matchedRows(wb,0,[{column,op,value}],'and');
  expect(rows('duplicate')).toEqual([1,3]);expect(rows('unique')).toEqual([2,4]);
  expect(rows('sameColumn','Код','Значение')).toEqual([4]);
  expect(rows('formula','Значение')).toEqual([2,3]);
  expect(rows('error','Значение')).toEqual([3]);
  expect(rows('between','Значение','2;5')).toEqual([2]);
  expect(rows('inList','Код','Б;В')).toEqual([2,4]);
});
it('скобки объединяют проверки двух таблиц, цены и формулы защищены',()=>{
  const {wb}=book({Т1:[['Артикул','Остаток','Ціна'],['a',20,10],['b',1,2],['c',30,5]],Т9:[['Артикул','Залишок','Цена'],['a',0,7],['b',1,5],['c',0,'=5+1']]});
  const p=planKeyTransfer(wb,1,readSourceTable(wb,0,''),{key:'Артикул',columns:['Ціна'],addMissing:false,fill:'higher',
    logic:'1 И (2 ИЛИ НЕ 3)',sourceFilter:{conditions:[{column:'Остаток',op:'gt',value:10}],join:'and'},
    targetFilter:{conditions:[{column:'Залишок',op:'eq',value:0},{column:'Цена',op:'formula'}],join:'or'}});
  expect(p.writes.map(w=>w.value)).toEqual([10]);expect(p.protectedFormulas).toBe(1);
});
it('похожие названия нельзя записать без подтверждения',()=>{
  const {wb}=book({Т1:[['Товар','Цена'],['Молоко 1л',10]],Т9:[['Товар','Цена'],['Молоко 2л',null],['Молоко 3л',null]]});
  const table=readSourceTable(wb,0,'');
  const params={key:'Товар',similarity:70,columns:['Цена'],addMissing:false,fill:'empty' as const};
  expect(()=>planKeyTransfer(wb,1,table,params)).toThrow(/сопоставить/);
  expect(planKeyTransfer(wb,1,table,{...params,chosen:[{source:'молоко 1л',target:'молоко 3л'}]}).writes[0].row).toBe(2);
});
it('перераспределение по магазинам в одном столбце, при нехватке ничего не меняется',()=>{
  const {wb,h}=book({Лист:[['Артикул','Магазин','Остаток','Размер'],['a','Т1',20,'М'],['a','Т9',3,'М'],['a','Т1',7,'Л'],['a','Т9',1,'Л']]});
  const call={op:'redistributeStock',params:{storeColumn:'Магазин',keys:['Артикул'],quantity:'Остаток',from:'Т1',targets:['Т9'],stock}};
  h.execute('',[call]);expect(wb.hf.getSheetValues(0).slice(1).map(x=>x[2])).toEqual([15,8,2,6]);
  const before=snapshot(wb);expect(()=>h.execute('',[call])).toThrow();expect(snapshot(wb)).toEqual(before);
});
async function shops(){
  const svc=new CoreService(join(dir,'copies'));
  const docs=[];
  for(const [name,n] of [['Т1',20],['Т9',3],['Т8',0]] as const){
    const path=join(dir,name+'.xlsx');
    const b=new ExcelJS.Workbook();
    b.addWorksheet('Склад').addRows([['Артикул','Остаток','Размер','Товар','Цена'],['00125',n,'М','Чай',42],['00125',n,'Л','Чай',25]]);
    await b.xlsx.writeFile(path);
    docs.push(await svc.open(path));
  }
  const [a,b,c]=docs.map(x=>x.docId);
  const read=async(id:string)=> (await svc.cellInfo(id,0,1,1)).text;
  return {svc,a,b,c,read};
}
it('две книги, защита повторного запроса, отчёт по снимку, отмена и повтор',async()=>{
  const {svc,a,b,read}=await shops();
  const cmd={sheet:0,text:'Перекинь по 5 штук каждого товара с Т1 в Т9.',requestId:'x'};
  const r=await svc.command(b,cmd);
  expect(r.ok,JSON.stringify(r)).toBe(true);
  expect((await svc.command(b,cmd)).ok).toBe(false);
  expect(await Promise.all([read(a),read(b)])).toEqual(['15','8']);
  const path=join(dir,'итог.xlsx');
  await svc.exportKeyReport(null,path);
  const report=new ExcelJS.Workbook();await report.xlsx.readFile(path);
  expect(report.getWorksheet(t('recon.changes'))!.getRow(2).values).toEqual([undefined,'00125 / М','Чай','B2','B2',20,3,5,15,8,t('recon.no')]);
  await svc.undo(b);expect(await Promise.all([read(a),read(b)])).toEqual(['20','3']);
  await expect(svc.exportKeyReport(null,path)).rejects.toThrow();
  await svc.redo(a);expect(await Promise.all([read(a),read(b)])).toEqual(['15','8']);
  const next=await svc.command(b,{sheet:0,text:'Теперь то же самое для Т8'});
  expect(next).toMatchObject({kind:'plan',transfer:{stock:{amount:5}}});
});
it('пропуски, фильтр и отказ записать отчёт поверх оригинала',async()=>{
  const {svc,a,b}=await shops();
  const opts={label:'',from:{docId:a,sheet:0},to:{docId:b,sheet:0},key:['Артикул','Размер'],move:false,fill:'higher' as const,columns:['Остаток'],addMissing:false,reportFilter:'quantity' as const};
  expect(await svc.keyPreview(opts)).toMatchObject({ok:true,preview:{count:2,reviewCount:2}});
  await expect(svc.exportKeyReport(opts,join(dir,'Т1.xlsx'))).rejects.toThrow();
  await svc.exportKeyReport(opts,join(dir,'сверка.xlsx'),'price');
  const r=new ExcelJS.Workbook();await r.xlsx.readFile(join(dir,'сверка.xlsx'));
  expect(r.worksheets[1].rowCount).toBe(1);
});
