import {readFileSync} from 'node:fs';
import vm from 'node:vm';
export function makeSnapshot(now=new Date()){
  const ctx=vm.createContext({});
  vm.runInContext(readFileSync(new URL('../Code.gs',import.meta.url),'utf8'),ctx,{timeout:1000});
  const categories=vm.runInContext('DEFAULT_CATEGORIES_.slice()',ctx);
  const expenses=[];
  for(let offset=5;offset>=0;offset--){
    const month=new Date(Date.UTC(now.getUTCFullYear(),now.getUTCMonth()-offset,1)).toISOString().slice(0,7);
    for(let j=0;j<8;j++){
      const n=expenses.length+1,date=month+'-'+String(Math.min(offset===0?now.getUTCDate():28,1+j*3)).padStart(2,'0');
      const cash=j%3===1?0:500+(n*125)%1800,bank=j%3===0?0:1000+(n*325)%4500;
      const category=categories[(j+offset)%categories.length];
      expenses.push({rowNumber:n+5,slNo:n,version:'demo-'+n,date,monthKey:month,monthLabel:ctx.formatMonthLabel_(month),vendor:'Sample vendor '+String(n).padStart(2,'0'),category,cash,bank,total:cash+bank,remarks:'Fictional voucher '+n,totalMismatch:false});
    }
  }
  const pendingForms={sheetFound:true,items:[{formRowNumber:2,version:'demo-pending-1',blocked:false,fields:[{label:'Vendor / Particulars',value:'Sample repair service'},{label:'Proposed amount',value:'1250'},{label:'Payment mode',value:'Bank / UPI'}],prefill:{date:now.toISOString().slice(0,10),vendor:'Sample repair service',category:categories[1],cash:0,bank:1250,remarks:'Fictional pending bill'}},{formRowNumber:3,version:'demo-pending-2',blocked:true,fields:[{label:'Vendor / Particulars',value:'Sample supply service'},{label:'Review',value:'Example interrupted import'}],prefill:{}}]};
  const analytics=ctx.computeAnalytics_(expenses,categories);
  return JSON.parse(JSON.stringify({expenses,categories,pendingForms,...analytics,dataHealth:{totalMismatchCount:0,unknownDateCount:0,blockedImports:1},syncedAt:'fictional snapshot'}));
}
