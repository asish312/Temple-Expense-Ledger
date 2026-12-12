import {test} from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {createHash} from 'node:crypto';
import vm from 'node:vm';
import {createRequire} from 'node:module';
import {makeSnapshot} from '../scripts/demo-fixture.mjs';
const {createRunner}=createRequire(import.meta.url)('../scripts/demo-adapter.cjs');
const context=vm.createContext({console:{warn(){},log(){},error(){}},Utilities:{DigestAlgorithm:{SHA_256:'SHA256'},Charset:{UTF_8:'UTF8'},computeDigest:(_,value)=>Array.from(createHash('sha256').update(value).digest()),formatDate:d=>new Date(d).toISOString().slice(0,10)}});
vm.runInContext(readFileSync(new URL('../Code.gs',import.meta.url),'utf8'),context);
const valid={date:'2026-12-01',vendor:'Sample vendor',category:'Utilities',cash:1.25,bank:2.5,remarks:'Example'};
test('strict date, amounts, category, and spreadsheet formula safety',()=>{
  const validate=p=>context.validatePayload_(p,['Utilities']);
  assert.equal(validate(valid).cash,1.25);
  for(const p of [{date:'2026-02-31'},{cash:'abc123'},{cash:Infinity},{bank:-1},{cash:1.234},{category:'Unconfigured'},{vendor:'a'.repeat(201)},{remarks:'x'.repeat(501)},{cash:0,bank:0}])assert.throws(()=>validate({...valid,...p}));
  assert.equal(context.safeCellText_('=1+1'),"'=1+1");
  assert.equal(context.safeCellText_('+SUM(1,2)'),"'+SUM(1,2)");
  assert.equal(context.formatInr_(1234.56),'1,234.56');
});
test('stale edit/delete snapshot rejected; changed row cannot be mistaken for original',()=>{
 let row=[1,'2026-12-01','Sample vendor','Utilities',1,2,3,''];
 const sheet={getRange:()=>({getValues:()=>[row]})};
 const token=context.rowVersion_(row);assert.doesNotThrow(()=>context.assertExpenseVersion_(sheet,6,token));
 row=[2,'2026-12-02','Another vendor','Utilities',1,2,3,''];
 assert.throws(()=>context.assertExpenseVersion_(sheet,6,token),/changed or moved/);
 assert.throws(()=>context.assertExpenseVersion_(sheet,6,''));
});
test('duplicate, blocked, and stale pending rows denied',()=>{
 const rows=[['Date','Vendor','Import Status'],['2026-12-01','Example',''],['2026-12-02','Already imported','Imported'],['2026-12-03','Interrupted','Importing']];
 const sheet={getLastRow:()=>rows.length,getLastColumn:()=>3,getRange:()=>({getValues:()=>rows})};
 const ss={getSheetByName:()=>sheet};const cfg={SHEET_FORM_RESPONSES:'Form Responses',IMPORT_STATUS_HEADER:'Import Status',CATEGORIES:['Utilities']};
 const pending=context.readPendingForms_(ss,cfg,'UTC');assert.equal(pending.items.length,2);assert.equal(pending.items[1].blocked,true);
 const token=pending.items[0].version;assert.doesNotThrow(()=>context.assertPendingVersion_(ss,cfg,'UTC',2,token));
 assert.throws(()=>context.assertPendingVersion_(ss,cfg,'UTC',3,'anything'));assert.throws(()=>context.assertPendingVersion_(ss,cfg,'UTC',4,pending.items[1].version));
 rows[1][2]='Imported';assert.throws(()=>context.assertPendingVersion_(ss,cfg,'UTC',2,token));
});
test('recorded total discrepancy visible without modifying workbook',()=>{
 const rows=[[1,'2026-12-01','Sample','Utilities',25.25,75,999,'']];
 const sheet={getLastRow:()=>6,getRange:()=>({getValues:()=>rows})};const [e]=context.readExpenses_(sheet,6,'UTC');assert.equal(e.total,100.25);assert.equal(e.totalMismatch,true);
});
test('fictional dataset reconciles by month, category and payment channel',()=>{
 const d=makeSnapshot(new Date('2026-12-13T00:00:00Z'));assert.equal(d.expenses.length,48);assert.equal(d.monthlyBreakdown.length,6);assert.equal(d.summary.totalExpenses,d.summary.totalCash+d.summary.totalBank);assert.equal(d.summary.totalExpenses,d.monthlyBreakdown.reduce((s,x)=>s+x.total,0));assert.equal(d.summary.totalExpenses,d.categoryBreakdown.reduce((s,x)=>s+x.total,0));assert.ok(d.expenses.every(e=>e.vendor.startsWith('Sample vendor')&&e.date<='2026-12-13'));
});
test('public adapter returns copies and refuses every mutation and export',async()=>{
 const d=makeSnapshot();const call=k=>new Promise((resolve,reject)=>createRunner(()=>d).withSuccessHandler(resolve).withFailureHandler(reject)[k]());const a=await call('getAppData');a.expenses.length=0;assert.equal((await call('getAppData')).expenses.length,48);
 for(const k of ['addExpense','updateExpense','deleteExpense','importFormResponse','dismissFormResponse','exportExpenseViewPdf','runAllTests','unknown'])await assert.rejects(call(k),/Read-only demo/);
});
