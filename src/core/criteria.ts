// i18n-ok-file: разбор логических выражений и масок.
import { OpError } from './errors';

type Predicate = (values:boolean[])=>boolean;
// Нумерация сначала по источнику, затем по получателю. Никогда не исполняем введённый текст как код.
export function compileLogic(input:string,count:number):Predicate {
  const fail=():never=>{throw new OpError('badLogic')};
  if(input.length>512)fail();
  const tokens=input.toLowerCase().match(/\d+|[а-яё]+|\S/g)??[];
  let i=0;
  function primary():Predicate {
    const token=tokens[i++];
    if(token==='не'){const part=primary();return v=>!part(v);}
    if(token==='('){const inner=or();if(tokens[i++]!==')')fail();return inner;}
    const k=Number(token);
    if (!Number.isInteger(k)||k<1||k>count)fail();
    return v=>v[k-1];
  }
  function and():Predicate {
    const parts=[primary()];
    while(tokens[i]==='и'){i++;parts.push(primary());}
    return v=>parts.every(f=>f(v));
  }
  function or():Predicate {
    const parts=[and()];
    while(tokens[i]==='или'){i++;parts.push(and());}
    return v=>parts.some(f=>f(v));
  }
  const fn=or();
  if(i!==tokens.length)fail();
  return fn;
}

// Подмножество регулярных выражений без возвратов, групп, ссылок и выполнения кода.
// Для каждого символа поддерживаем множество достижимых состояний. Время O(текст × шаблон).
export function compilePattern(pattern:string,mask:boolean) {
  const fail=():never=>{throw new OpError('badPattern')};
  if(!pattern || pattern.length>128)fail();
  const left=mask||pattern.startsWith('^'), right=mask||pattern.endsWith('$')&&!pattern.endsWith('\\$');
  const input=mask?pattern:pattern.slice(left?1:0,right?-1:undefined);
  type Unit={test:(s:string)=>boolean;repeat:boolean;optional:boolean};
  const units:Unit[]=[];
  for(let i=0;i<input.length;i++){
    const ch=input[i];
    let test=(s:string)=>s.toLowerCase()===ch.toLowerCase();
    if (mask) {
      if(ch==='*'||ch==='?')test=()=>true;
      units.push({test,repeat:ch==='*',optional:ch==='*'});continue;
    }
    if(ch==='.')test=()=>true;
    else if(ch==='\\'){
      const c=input[++i];if(!c||/\d/.test(c))fail();
      test=c==='d'?s=>/\d/.test(s):c==='s'?s=>/\s/.test(s):c==='w'?s=>/[\p{L}\d_]/u.test(s):s=>s.toLowerCase()===c.toLowerCase();
    } else if(ch==='['){
      const close=input.indexOf(']',i+1);
      if(close<=i+1)fail();
      let re:RegExp;
      try{re=new RegExp(input.slice(i,close+1),'iu');}catch{return fail();}
      test=s=>re.test(s);i=close;
    } else if('(){}|?+*^$]'.includes(ch))fail();
    const q=input[i+1];
    if(q==='?'||q==='+'||q==='*')i++;
    units.push({test,repeat:q==='*'||q==='+',optional:q==='*'||q==='?'});
  }
  return (s:string)=>{
    let active=new Set([0]);
    const expand=()=>{for(const i of active)if(units[i]?.optional)active.add(i+1);};
    expand();
    for(const c of s){
      if(!right&&active.has(units.length))return true;
      const next=new Set<number>();
      if(!left)next.add(0);
      for(const i of active){
        const unit=units[i];
        if(unit?.test(c)){next.add(i+1);if(unit.repeat)next.add(i);}
      }
      active=next;expand();
    }
    return active.has(units.length);
  };
}
