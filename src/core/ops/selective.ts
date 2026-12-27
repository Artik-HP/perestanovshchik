import { z } from 'zod';
import { cellKey, rectsIntersect, type Rect } from '../address';
import { t } from '../i18n';
import { OpError } from '../errors';
import { isDateFormat } from '../format';
import { isEmptyContent } from '../workbook';
import { relocate, type Pos } from '../relocate';
import { protectText } from '../text';
import { checkInSheet, parseRangeArg, zRange, zSheet } from './common';
import { defineOp } from './types';

const single = (p: Pos): Rect => ({ r1:p.row, r2:p.row, c1:p.col, c2:p.col });
const id = (p: Pos) => p.sheet + ':' + cellKey(p.row,p.col);
export const selectiveMove = defineOp({
  name:'selectiveMove', title:t('cmd.selective'), description:t('select.text'),
  schema:z.object({
    sheet:zSheet, ranges:z.array(zRange).min(1), to:zRange.optional(),
    destination:z.enum(['address','row','column','cell','cycle']).default('address'),
    kind:z.enum(['filled','number','text','date','formula','result','style','blankStyle','all']).default('filled'),
    keepStyle:z.boolean().default(false), visible:z.boolean().default(false),
  }),
  check(_wb,p) {
    if ((p.destination === 'address' && !p.to) || (p.destination === 'cycle' && p.ranges.length < 2)) throw new OpError('selectAddress');
  },
  apply(wb,p) {
    const blocks = p.ranges.map(s => parseRangeArg(wb,s,p.sheet));
    const first = blocks[0];
    const cycle = p.destination === 'cycle';
    const addr = p.to && !cycle ? parseRangeArg(wb,p.to,p.sheet) : first;
    const dest = addr.sheet;
    const size = wb.size(dest);
    const meta = wb.meta.get(dest)!;
    const empty = (r:number,c:number) => isEmptyContent(wb.raw(dest,r,c)) && !meta.merges.some(m=>r>=m.r1 && r<=m.r2 && c>=m.c1 && c<=m.c2);
    let r0 = addr.rect.r1, c0 = addr.rect.c1;
    // Свободное место должно вмещать весь блок: одна пустая строка посреди таблицы для трёх строк не подходит.
    const height = Math.max(...blocks.map(b=>b.rect.r2)) - Math.min(...blocks.map(b=>b.rect.r1)) + 1;
    const width = Math.max(...blocks.map(b=>b.rect.c2)) - Math.min(...blocks.map(b=>b.rect.c1)) + 1;
    const gap = (length:number, need:number, free:(i:number)=>boolean) => {
      let start = 0;
      for (let i=0;i<length && i-start<need;i++) if (!free(i)) start = i+1;
      return start;
    };
    if (p.destination === 'row') {
      c0=0;
      r0=gap(size.rows, height, (r)=>{
        if (meta.hiddenRows?.has(r)) return false;
        for (let c=0;c<size.cols;c++) if (!empty(r,c)) return false;
        return true;
      });
    } else if (p.destination === 'column') {
      r0=0;
      c0=gap(size.cols, width, (c)=>{
        for (let r=0;r<size.rows;r++) if (!empty(r,c)) return false;
        return true;
      });
    }
    const stylesOnly = !cycle && (p.kind==='style' || p.kind==='blankStyle');
    const batch: {from:Pos;to:Pos}[] = [];
    const destinations = new Set<string>();
    const moves = new Map<string,Pos>();
    const baseR = Math.min(...blocks.map(b=>b.rect.r1));
    const baseC = Math.min(...blocks.map(b=>b.rect.c1));
    let cursor = 0;
    for (const [i,b] of blocks.entries()) {
      const a = b.rect;
      checkInSheet(a);
      const next = blocks[(i+1)%blocks.length];
      if (cycle && (next.rect.r2-next.rect.r1!==a.r2-a.r1 || next.rect.c2-next.rect.c1!==a.c2-a.c1 ||
          blocks.some((x,j)=>i!==j && x.sheet===b.sheet && rectsIntersect(x.rect,a)))) throw new OpError('selectCycle');
      const sm = wb.meta.get(b.sheet)!;
      for(let row=a.r1;row<=a.r2;row++){
        if (!cycle && p.visible && sm.hiddenRows?.has(row)) continue;
        for(let col=a.c1;col<=a.c2;col++){
          const from = {sheet:b.sheet,row,col};
          if(moves.has(id(from))) continue;
          const raw = wb.raw(b.sheet,row,col);
          const style = sm.cells.get(cellKey(row,col))?.style;
          const blank = isEmptyContent(raw);
          const formula = typeof raw==='string' && raw.startsWith('=');
          const date = typeof raw==='number' && isDateFormat(style?.numFmt as string | undefined);
          if (!cycle && !({ filled:!blank, number:typeof raw==='number'&&!date, text:typeof raw==='string'&&!formula&&!blank,
            date, formula, result:formula, style:!!style, blankStyle:blank&&!!style, all:true })[p.kind]) continue;
          let to:Pos = cycle ? {sheet:next.sheet,row:next.rect.r1+row-a.r1,col:next.rect.c1+col-a.c1}
            : {sheet:dest,row:r0+row-baseR,col:c0+col-baseC};
          if (p.destination==='cell') {
            const width = Math.max(1,size.cols);
            while(!empty(Math.floor(cursor/width),cursor%width)) cursor++;
            to={sheet:dest,row:Math.floor(cursor/width),col:cursor%width};
            cursor++;
          }
          checkInSheet(single(to));
          if (sm.merges.some(m=>rectsIntersect(m,single(from))) || wb.meta.get(to.sheet)!.merges.some(m=>rectsIntersect(m,single(to)))) throw new OpError('selectMerge');
          if (destinations.has(id(to)) || (['row','column'].includes(p.destination) && !empty(to.row,to.col))) throw new OpError('selectOccupied');
          destinations.add(id(to)); moves.set(id(from),to); batch.push({from,to});
        }
      }
    }
    if (!batch.length) throw new OpError('noMatches');
    const styleAt = (p:Pos) => wb.meta.get(p.sheet)!.cells.get(cellKey(p.row,p.col))?.style;
    const setStyle = (p:Pos,style:ReturnType<typeof styleAt>) => {
      const cells = wb.metaW(p.sheet).cells, k = cellKey(p.row,p.col);
      const cell = {...cells.get(k)};
      if (style) cell.style=style; else delete cell.style;
      if (Object.keys(cell).length) cells.set(k,cell); else cells.delete(k);
    };
    let overwritten = 0;
    if (stylesOnly) {
      const styles=batch.map(b=>styleAt(b.from));
      for (const {from} of batch) setStyle(from,undefined);
      batch.forEach(({to},i)=>setStyle(to,styles[i]));
    } else {
      const styles=p.keepStyle ? batch.flatMap(b=>[b.from,b.to].map(pos=>({pos,style:styleAt(pos)}))) : [];
      const results=!cycle && p.kind==='result' ? batch.map(({from})=>{
        const value=wb.value(from.sheet,from.row,from.col);
        if(value!==null && typeof value==='object') throw new OpError('selectFormulaError');
        return typeof value==='string'?protectText(value):value;
      }) : null;
      overwritten=relocate(wb,{sources:batch.map(({from})=>({sheet:from.sheet,rect:single(from)})),map:p=>moves.get(id(p))!}).overwritten;
      if (results) wb.mutate(()=>batch.forEach(({to},i)=>wb.hf.setCellContents(to,results[i])));
      for(const {pos,style} of styles) setStyle(pos,style);
    }
    return {description:t('select.done',{n:batch.length}),overwritten,notes:[]};
  },
});
