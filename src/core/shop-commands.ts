// i18n-ok-file
// Словарь распознавания. Все сообщения и подписи хранятся в русском словаре интерфейса.
import { rectToA1,colToLetters } from './address';
import type { ParseContext } from './commands';
import { docsOf, resolvePlace, type ParsedTransfer, type Place } from './free-transfer';
import type { OpCall } from './history';
import type { Stock } from './stock-schema';
import { fold, norm } from './words';
import type { ReportFilter } from '../service/types';

export type ShopAction =
 | { action:'reconcile'|'transferByKey'; from?:Place; to?:Place; filter?:ReportFilter; preset?:Partial<ParsedTransfer> }
 | { action:'lastReport'|'selective'|'unmatched'|'union' }
 | { action:'again'; target?:Place; min?:number }
 | { action:'transfer'; params:ParsedTransfer }
 | { action:'op'; call:OpCall }
 | { action:'missing'; name:string };

const words: Record<string,number> = {ноль:0,один:1,одного:1,два:2,двух:2,три:3,трех:3,четыре:4,пять:5,пяти:5,шесть:6,семь:7,восемь:8,девять:9,десять:10,десяти:10};
const value=(s:string)=>words[s] ?? Number(s.replace(',','.'));
const stockName=/^(остаток|остатки|залишок|залишки|количество|кількість|stock|qty)$/i;
export function shopAction(text:string, ctx:ParseContext): ShopAction | undefined {
  const s=norm(text).replace(/[.!?]+$/,'').replace(/^(пожалуйста|будь ласка),?\s+/,'')
    .replace('первого магазина','т1').replace('в девятый','в т9').replace('перенси ','перенеси ');
  const docs=docsOf(ctx);
  const here={docId:docs.find(d=>d.current)!.id,sheet:ctx.sheet};
  const find=(n:string)=>resolvePlace(n,ctx,docs);
  const same=(a:Place,b:Place)=>a.docId===b.docId && a.sheet===b.sheet;
  const headers=(p:Place)=>docs.find(d=>d.id===p.docId)?.sheets.find(x=>x.name===p.sheet)?.headers??[];
  const other=(p:Place)=>{
    const peers=docs.flatMap(d=>d.sheets.map(x=>({docId:d.id,sheet:x.name}))).filter(x=>!same(p,x));
    return peers.length===1?peers[0]:undefined;
  };
  const call=(op:string,params:Record<string,unknown>):ShopAction=>({action:'op',call:{op,params:{sheet:ctx.sheet,...params}}});
  if (/^(?:а теперь )?(сделай|сохрани|выгрузи) отчет( по последнему переносу)?$/.test(s)) return {action:'lastReport'};
  if (/^собери (товары|данные) из всех открытых файлов в одну таблицу$/.test(s)) return {action:'union'};
  if (/^сделай (новый )?лист с товарами,? которые не удалось перенести$/.test(s)) return {action:'unmatched'};
  if (/^перенеси только числовые значения,? оформление оставь$/.test(s)) return {action:'selective'};
  if (/^перенеси (все )?выделен(ие|ное) в перв(ую|ый) свободн(ую|ый) (строку|столбец|ячейку)$/.test(s) && ctx.selection)
    return call('selectiveMove',{ranges:[rectToA1(ctx.selection)],destination:s.endsWith('строку')?'row':s.endsWith('столбец')?'column':'cell',kind:'filled'});
  if (/^убери дубликаты на отдельный лист,? оставь последние записи$/.test(s))
    return call('moveDuplicates',{keep:'last',to:{sheet:'Дубликаты'}});
  if (/^разложи товары по (отдельным )?листам по поставщикам$/.test(s)) return call('splitByColumn',{column:'Поставщик'});
  if (/^поставь сначала артикул,? потом название,? потом цену$/.test(s))
    {
      const front=['Артикул',ctx.headers.find(h=>/^(название|товар|наименование)$/i.test(h))??'Название','Цена'];
      const rest=ctx.headers.flatMap((h,i)=>front.some(f=>norm(f)===norm(h))?[]:['#'+colToLetters(i)]);
      return call('reorderColumns',{order:[...front,...rest]});
    }
  if (/^поменяй местами приход и продажу$/.test(s)) {
    const order=ctx.headers.map((_,i)=>i);
    const a=ctx.headers.findIndex(h=>/^приход$/i.test(h)), b=ctx.headers.findIndex(h=>/^продажа( покупателю)?$/i.test(h));
    if(a>=0&&b>=0) {
      [order[a],order[b]]=[b,a];
      return call('reorderColumns',{order:order.map(i=>ctx.headers[i]||'#'+colToLetters(i))});
    }
  }
  const repeat=/^(?:а )?(?:теперь |повтори )?(?:то же самое|предыдущую команду) для (?:магазина )?([тt]\d+|другого магазина)$/.exec(s);
  if(repeat) {
    if(repeat[1]==='другого магазина')return {action:'again'};
    const target=find(repeat[1]);
    return target?{action:'again',target}:{action:'missing',name:repeat[1]};
  }
  const refine=/^только где остаток больше (\S+)$/.exec(s);
  if(refine && Number.isFinite(value(refine[1])))return {action:'again',min:value(refine[1])};
  const ids:string[]=s.match(/[тt]\d+/g)??[];
  const a=ids[0] && find(ids[0]), b=ids[1] && find(ids[1]);
  if (/^(сравни|сверь) (магазины )?[тt]\d+ и [тt]\d+$/.test(s))
    return a&&b?{action:'reconcile',from:a,to:b,filter:'different'}:{action:'missing',name:ids[a?1:0]};
  if (/^покажи,? каких товаров нет в [тt]\d+$/.test(s))
    return a?{action:'reconcile',from:same(a,here)?other(a):here,to:a,filter:'missing'}:{action:'missing',name:ids[0]};
  if (/^покажи,? где отличаются остатки$/.test(s))return {action:'reconcile',filter:'quantity'};
  if (/^сопоставь товары по артикулу, размеру и цвету$/.test(s))return {action:'reconcile',preset:{key:['Артикул','Размер','Цвет']}};
  const pair=(preset:Partial<ParsedTransfer>,from?:Place,to?:Place):ShopAction=>{
    if(!from||!to||same(from,to))return {action:'transferByKey',from,to,preset};
    return {action:'transfer',params:{from,to,move:false,fill:'empty',addMissing:false,...preset}};
  };
  if (/^заполни пустые цены по совпадающим штрихкодам$/.test(s)) return pair({key:'Штрихкод',columns:['Цена']},other(here),here);
  if (/^заповни залишки за артикулом$/.test(s)) return pair({key:'Артикул',columns:[ctx.headers.find(h=>stockName.test(h))??'Залишок']},other(here),here);
  if (/^перемісти тільки ті товари,? яких немає в іншому магазині$/.test(s)) return pair({onlyMissing:true,move:true},here,other(here));
  if (/^перенеси только те товары,? которых нет в [тt]\d+$/.test(s))
    return a?pair({onlyMissing:true,move:true},same(a,here)?other(a):here,a):{action:'missing',name:ids[0]};
  const category=/^перенеси (?:все )?товары категории (.+?),? кроме (.+)$/.exec(s);
  if(category) return pair({move:true,sourceFilter:{join:'and',conditions:[{column:'Категория',op:'eq',value:category[1]},
    {column:'Цвет',op:'ne',value:category[2].replace(/ых$/,'ый')}]}},here);
  const above=/^перенеси только товары,? которых на [тt]\d+ больше (\S+)$/.exec(s);
  if(above && Number.isFinite(value(above[1])))return a?pair({move:true,sourceFilter:{join:'and',conditions:[{column:headers(a).find(h=>stockName.test(h))??'Остаток',op:'gt',value:value(above[1])}]}},a):{action:'missing',name:ids[0]};
  const fixed=/^(?:перекинь|перенеси|передай|перемести) (?:по )?(\S+) (?:шт|шт\.|штук[иу]?|одиниць)(?: каждого товара)? (?:с|из|з) [тt]\d+ (?:в|на|у) [тt]\d+(?:(?:, | и )[тt]\d+)*$/.exec(s);
  const top=/^если на [тt]\d+ меньше (\S+) (?:шт|штук),? пополни до (\S+) с [тt]\d+$/.exec(s);
  const surplus=/^перенеси (?:излишки|остатки) с [тt]\d+ в [тt]\d+,? оставь на [тt]\d+ минимум (\S+) шт.*$/.exec(s);
  const balance=/^выровняй остатки (?:между |с )?[тt]\d+ (?:и|в) [тt]\d+$/.test(s);
  if (fixed||top||surplus||balance) {
    if (surplus && fold(ids[0])!==fold(ids[2])) return {action:'transferByKey'};
    const amount=fixed?value(fixed[1]):top?value(top[2]):0;
    const stock:Stock={mode:fixed?'fixed':top?'topUp':surplus?'surplus':'balance',amount,reserve:surplus?value(surplus[1]):0,below:top?value(top[1]):undefined,precision:0};
    const names=top?[ids[1],ids[0]]:fixed?ids:ids.slice(0,2);
    const from=top?b:a,to=top?a:b;
    if (from&&to&&names.length===2) {
      const qty=headers(from).filter(h=>stockName.test(h)), dest=headers(to).filter(h=>stockName.test(h));
      if(qty.length!==1||dest.length!==1)return {action:'transferByKey',from,to,preset:{stock}};
      return pair({stock,fromKey:undefined,columns:[qty[0]],skipDuplicates:true},from,to);
    }
    const columns=names.map(n=>ctx.headers.find(h=>fold(n)===fold(h)));
    if (columns.every(Boolean))return call('redistributeStock',{from:columns[0],targets:columns.slice(1),stock});
    const storeColumn=ctx.headers.find(h=>/^(магазин|store)$/i.test(h));
    const keys=ctx.headers.filter(h=>/^(артикул|штрихкод|sku|размер|цвет|розмір|колір)$/i.test(h));
    if(storeColumn&&keys.length)return call('redistributeStock',{from:names[0],targets:names.slice(1),stock,storeColumn,keys,quantity:ctx.headers.find(h=>stockName.test(h))});
    return {action:'missing',name:ids[a?1:0]};
  }
  if (/^заполни пустые ячейки [тt]\d+ из [тt]\d+ по артикулу$/.test(s))return a&&b?pair({key:'Артикул'},b,a):{action:'missing',name:ids[a?1:0]};
  if (/^скопируй цены из [тt]\d+ в [тt]\d+,? но формулы не трогай$/.test(s))return a&&b?pair({columns:['Цена'],keepFormulas:true,fill:'all'},a,b):{action:'missing',name:ids[a?1:0]};
  if (/^(перенеси товари з [тt]\d+ в [тt]\d+,? де порожні клітинки|перекинь все с [тt]\d+ в [тt]\d+,? где нет остатков)$/.test(s)) {
    if(!a||!b)return {action:'missing',name:ids[a?1:0]};
    return pair(s.includes('остатков')?{move:true,fill:'emptyOrZero',targetFilter:{join:'or',conditions:[{column:'Остаток',op:'empty'},{column:'Остаток',op:'eq',value:0}]}}:{move:true},a,b);
  }
  if (/(штук|пополни|шт\. |минимум \d+|выровняй остатки)/.test(s) && ids.length) return {action:'transferByKey',preset:{stock:{mode:'fixed',amount:0,precision:0,reserve:0}}};
}
