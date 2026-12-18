import {Workbook,SpreadsheetFile,FileBlob} from '@oai/artifact-tool';
import fs from 'node:fs/promises';
const data=JSON.parse(await fs.readFile('intermediate/single.json','utf8'));
await fs.mkdir('intermediate/base',{recursive:true});
for(const [k,parts] of Object.entries(data)){
 if(parts.length===1 && !process.argv.includes('--all'))continue;
 const book=Workbook.create();
 const sh=book.worksheets.add('表'+k);
 for(const t of parts){
  sh.showGridLines=false;
  t.X.slice(1).forEach((v,i)=>sh.getCell(0,i).format.columnWidthPx=(v-t.X[i])*4/3);
  t.Y.slice(1).forEach((v,i)=>sh.getCell(i+t.offset,0).format.rowHeight=v-t.Y[i]);
  for(const c of t.layout){
   const {i,j,p,q,s,size,align,edges,bold}=c;
   const range=sh.getRangeByIndexes(j+t.offset,i,q-j,p-i);
   if(q-j+p-i>2)range.merge();
   if(s) sh.getCell(j+t.offset,i).values=[[s]];
   range.format.font={name:bold?'黑体':'宋体',size,bold:false,color:'#000000'};
   range.format.horizontalAlignment=align;
   range.format.verticalAlignment='center';
   range.format.wrapText=true;
   const border={};
   for(const [e,style] of Object.entries(edges)) border[({L:'left',R:'right',T:'top',B:'bottom'})[e]]={style,color:'#000000'};
   if(Object.keys(border).length)range.format.borders=border;
  }
 }
 book.recalculate();
 const path='intermediate/base/'+k+'.xlsx';
 await (await SpreadsheetFile.exportXlsx(book)).save(path);
 const check=await SpreadsheetFile.importXlsx(await FileBlob.load(path));
 console.log(k,(await check.inspect({kind:'sheet',include:'id,name'})).ndjson);
}
