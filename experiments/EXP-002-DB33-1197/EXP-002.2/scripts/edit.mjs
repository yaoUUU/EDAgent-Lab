import fs from 'node:fs/promises';
import {SpreadsheetFile,FileBlob} from '@oai/artifact-tool';
const plan=JSON.parse(await fs.readFile('logs/plan.json','utf8'));
for (const [k,p] of Object.entries(plan)){
 const w=await SpreadsheetFile.importXlsx(await FileBlob.load('original/'+k+'.xlsx'));
 const s=w.worksheets.getItem(p.sheet);
 for(const a of p.adjust) if(a.old!==a.new)s.getRange('A'+a.row).format.rowHeight=a.new;
 for(const [addr,v] of Object.entries(p.values))s.getRange(addr).values=[[v]];
 await (await SpreadsheetFile.exportXlsx(w)).save('logs/'+k+'.xlsx');
 console.log(k);
}
