import { OpError } from './errors';
import { fold } from './words';

// Пары соседних символов. Индекс строится по названиям получателя, коды и артикулы не преобразуем.
function grams(text:string) {
  const s=' '+fold(text).replace(/\s+/g,' ')+' ';
  return new Set(Array.from({length:s.length-1},(_,i)=>s.slice(i,i+2)));
}

export function fuzzyKeys(index:Map<string,number[]>,keys:string[],minimum:number,chosen:{source:string;target:string}[]=[]){
  const available=new Set(keys);
  const sizes=new Map<string,number>();
  const byGram=new Map<string,string[]>();
  for(const [name,rows] of index) {
    if(available.has(name)||rows.length!==1)continue;
    const g=grams(name);
    sizes.set(name,g.size);
    for(const gram of g){
      const group=byGram.get(gram)??[];
      group.push(name);
      byGram.set(gram,group);
    }
  }
  const assigned=new Map<string,string>();
  const decisions=new Map(chosen.map(x=>[x.source,x.target]));
  const used=new Set<string>();
  for(const key of available){
    if(!key||index.has(key))continue;
    const g=grams(key);
    const hits=new Map<string,number>();
    for(const gram of g)for(const target of byGram.get(gram)??[]){
      if(!used.has(target))hits.set(target,(hits.get(target)??0)+1);
    }
    const candidates=[...hits].map(([target,n])=>({target,score:200*n/(g.size+sizes.get(target)!)}))
      .filter(x=>x.score>=minimum).sort((a,b)=>b.score-a.score);
    if(!candidates.length)continue;
    const answer=decisions.get(key);
    if(answer==='')continue;
    // Даже единственный похожий товар подтверждается человеком. Решение привязано к названиям.
    if(!answer||!candidates.some(x=>x.target===answer))throw new OpError('chooseName',{name:key},
      candidates.slice(0,12).map(x=>({label:x.target+' ('+Math.floor(x.score)+' %)',value:x.target})));
    assigned.set(key,answer);
    used.add(answer);
  }
  return assigned;
}
