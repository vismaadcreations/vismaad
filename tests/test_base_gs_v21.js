// Code.gs v21 (with app v15.73.0): a save that started from an older copy of a bill is refused and gets the row back. Made-up data.
const fs=require('fs'),vm=require('vm'),assert=require('assert'),crypto=require('crypto');
const FILE=process.env.GS||require('path').join(__dirname,'..','apps-script','Code.gs');
const src=fs.readFileSync(FILE,'utf8');

function fakeSheet(name,rows){
  const sh={name,rows,maxRows:Math.max(1000,rows.length),maxCols:Math.max(26,(rows[0]||[]).length),fmt:{},
    getName:()=>sh.name,getLastRow:()=>sh.rows.length,getLastColumn:()=>sh.rows.reduce((m,r)=>Math.max(m,r.length),0),
    getMaxRows:()=>sh.maxRows,getMaxColumns:()=>sh.maxCols,insertRowsAfter:(a,n)=>{sh.maxRows+=n;},insertColumnsAfter:(a,n)=>{sh.maxCols+=n;},
    getDataRange:()=>({getValues:()=>{const w=sh.getLastColumn();return sh.rows.map(r=>{const x=r.slice();while(x.length<w)x.push('');return x;});}}),
    getRange:(r,c,nr,nc)=>({getValues:()=>sh.rows.slice(r-1,r-1+nr).map(x=>{const y=x.slice(c-1,c-1+nc);while(y.length<nc)y.push('');return y;}),
      setValues:v=>{v.forEach((row,i)=>{sh.rows[r-1+i]=sh.rows[r-1+i]||[];row.forEach((x,j)=>sh.rows[r-1+i][c-1+j]=x);});},
      setNumberFormat:f=>{sh.fmt[c]=f;}}),
    appendRow:r=>sh.rows.push(r),deleteRow:i=>{sh.rows.splice(i-1,1);}};
  return sh;
}
function toRows(objs){if(!objs.length)return[];const h=[...new Set(objs.flatMap(o=>Object.keys(o)))];return[h].concat(objs.map(o=>h.map(k=>o[k]===undefined?'':o[k])));}
function makeCtx(data,opts={}){
  const props={},sheets={};let now=new Date('2026-12-23T06:00:00.000Z').getTime();
  Object.entries(data).forEach(([k,v])=>sheets[k]=fakeSheet(k,toRows(v)));
  const ss={getSheetByName:n=>sheets[n]||null,insertSheet:n=>(sheets[n]=fakeSheet(n,[])),getSheets:()=>Object.values(sheets)};
  const RealDate=Date;
  class FDate extends RealDate{constructor(...a){if(a.length)super(...a);else super(now);}static now(){return now;}}
  const ctx={console,Date:FDate,
    Utilities:{DigestAlgorithm:{SHA_256:'sha256'},Charset:{UTF_8:'utf8'},computeDigest:(a,s)=>[...crypto.createHash('sha256').update(String(s),'utf8').digest()].map(b=>b>127?b-256:b),getUuid:()=>crypto.randomUUID(),
      formatDate:(d,tz,f)=>new RealDate(d.getTime()+330*60000).toISOString().slice(0,10)},
    Session:{getScriptTimeZone:()=>'Asia/Kolkata',getEffectiveUser:()=>({getEmail:()=>'o@x.com'})},
    PropertiesService:{getScriptProperties:()=>({getProperty:k=>props[k]===undefined?null:props[k],setProperty:(k,v)=>{props[k]=String(v);},deleteProperty:k=>{delete props[k];}})},
    SpreadsheetApp:{openById:()=>ss,flush:()=>{}},
    ScriptApp:{getProjectTriggers:()=>[]},
    LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock:()=>{}}),getUserLock:()=>({tryLock:()=>true,releaseLock:()=>{}})},
    CacheService:{getScriptCache:()=>({get:()=>null,put:()=>{}})},
    ContentService:{MimeType:{JSON:'json',JAVASCRIPT:'js'},createTextOutput:t=>({text:t,setMimeType(m){this.mime=m;return this;}})},
    Logger:{log:()=>{}},MailApp:{getRemainingDailyQuota:()=>100,sendEmail:()=>{}}};
  vm.createContext(ctx);vm.runInContext(src,ctx);
  ctx.deviceAllowed=t=>t==='good-token';
  Object.assign(ctx,{_sheets:sheets,_tick:ms=>{now+=ms;},_now:()=>new RealDate(now).toISOString()});
  return ctx;
}
const get=(ctx,p)=>{const out=ctx.doGet({parameter:Object.assign({t:'good-token'},p)});const t=out.text;const m=/^[\w$.]+\((.*)\)$/s.exec(t);return JSON.parse(m?m[1]:t);};
const post=(ctx,b)=>JSON.parse(ctx.doPost({postData:{contents:JSON.stringify(Object.assign({t:'good-token'},b))},parameter:{}}).text);
const write=(ctx,sheet,recs)=>get(ctx,{action:'writeBatch',sheet,data:JSON.stringify(recs)});
const DATA=()=>({
  Invoices:[{id:'1',invNo:'INV/001',invUpdatedAt:'2026-12-01T00:00:00.000Z'},{id:'2',invNo:'INV/002',invUpdatedAt:'2026-12-02T00:00:00.000Z'}], // old rows: no sheet time
  Inventory:[{prodNo:'301',name:'Silk',updatedAt:'2026-12-01T00:00:00.000Z'}],
  Settings:[{id:'settings',address:'X',updatedAt:'2026-12-01T00:00:00.000Z'}],
  PopupState:[{id:'popup_state',data:'{}'}],DeletedIds:[{id:'9',deletedAt:'2026-12-01T00:00:00.000Z'}],
  PayClaims:[{id:'C1',price:'1500'}],PayRecs:[],BankAlerts:[],Coupons:[{id:'K1',code:'VC-50-ABCD'}],
  AllowedEmails:[{email:'o@x.com'}],Devices:[{tokenFingerprint:'fp',email:'o@x.com'}],
});
const tests=[];const T=(n,f)=>tests.push({n,f});
const ids=rows=>rows.map(r=>String(r.id||r.prodNo)).sort();


const OLD='2026-12-01T00:00:00.000Z',MID='2026-12-05T00:00:00.000Z',NEW='2026-12-09T00:00:00.000Z';
const row=(c,id)=>get(c,{action:'read',sheet:'Invoices'}).rows.find(r=>r.id===id);
const w1=(c,rec,base)=>get(c,{action:'write',sheet:'Invoices',data:JSON.stringify(rec),...(base===undefined?{}:{base})});
const wb=(c,recs,bases)=>get(c,{action:'writeBatch',sheet:'Invoices',data:JSON.stringify(recs),bases:JSON.stringify(bases)});
T('same start as the row: saved',()=>{const c=makeCtx(DATA());assert.ok(w1(c,{id:'1',invNo:'X',invUpdatedAt:NEW},OLD).ok);assert.equal(row(c,'1').invNo,'X');});
T('row changed after the start: refused, nothing written, the row comes back as text',()=>{const c=makeCtx(DATA());w1(c,{id:'1',invNo:'A',html:'<b>',invUpdatedAt:MID},OLD);
  const r=w1(c,{id:'1',invNo:'B',invUpdatedAt:NEW},OLD);assert.equal(r.error,'conflict');assert.equal(r.conflict,true);assert.equal(r.row.invNo,'A');assert.equal(r.row.invUpdatedAt,MID);assert.ok(!('html' in r.row));assert.equal(row(c,'1').invNo,'A');});
T('row older than the start (put back by an old device): saved',()=>{const c=makeCtx(DATA());assert.ok(w1(c,{id:'1',invNo:'B',invUpdatedAt:NEW},MID).ok);});
T('no start, blank or rubbish start: saved as before (older app versions)',()=>{for(const b of [undefined,'','null','abc','<x>']){const c=makeCtx(DATA());w1(c,{id:'1',invNo:'A',invUpdatedAt:NEW});assert.ok(w1(c,{id:'1',invNo:'B',invUpdatedAt:MID},b).ok,String(b));}});
T('a new bill with a start is added',()=>{const c=makeCtx(DATA());assert.ok(w1(c,{id:'77',invNo:'N',invUpdatedAt:NEW},OLD).ok);assert.equal(row(c,'77').invNo,'N');});
T('batch: only the changed bill is refused, the others are saved, order kept',()=>{const c=makeCtx(DATA());w1(c,{id:'2',invNo:'Z',invUpdatedAt:NEW});
  const r=wb(c,[{id:'1',invNo:'P'},{id:'2',invNo:'Q'},{id:'9',invNo:'R'}],[OLD,'2026-12-02T00:00:00.000Z','']);assert.deepEqual(r.results.map(x=>!!x.ok),[true,false,true]);assert.equal(r.results[1].row.invNo,'Z');assert.deepEqual(['1','2','9'].map(i=>row(c,i).invNo),['P','Z','R']);});
T('batch with a short or missing list of starts still saves',()=>{const c=makeCtx(DATA());assert.ok(wb(c,[{id:'1',invNo:'P'},{id:'2',invNo:'Q'}],[]).results.every(x=>x.ok));assert.ok(write(c,'Invoices',[{id:'1',invNo:'S'}]).results[0].ok);});
T('POST takes base too',()=>{const c=makeCtx(DATA());w1(c,{id:'1',invNo:'A',invUpdatedAt:MID});const r=post(c,{action:'write',sheet:'Invoices',data:{id:'1',invNo:'B'},base:OLD});assert.equal(r.conflict,true);
  const b=post(c,{action:'writeBatch',sheet:'Invoices',data:[{id:'1',invNo:'B'}],bases:[OLD]});assert.equal(b.results[0].conflict,true);});
T('a change time kept as a real date in the sheet is understood',()=>{const c=makeCtx(DATA());const sh=c._sheets.Invoices,k=sh.rows[0].indexOf('invUpdatedAt');sh.rows[1][k]=new Date(NEW);assert.equal(w1(c,{id:'1',invNo:'B'},OLD).conflict,true);});
T('other tabs are never checked',()=>{const c=makeCtx(DATA());assert.ok(get(c,{action:'write',sheet:'Inventory',data:JSON.stringify({prodNo:'301',name:'N'}),base:'2020-01-01T00:00:00.000Z'}).ok);});
T('security: base needs a signed-in device and is never written to the sheet',()=>{const c=makeCtx(DATA());assert.ok(get(c,{t:'bad',action:'write',sheet:'Invoices',data:'{"id":"1"}',base:OLD}).error);w1(c,{id:'1',invNo:'B'},OLD);assert.ok(!c._sheets.Invoices.rows[0].some(h=>/^bases?$/.test(h)));});
let bad=0;for(const t of tests){try{t.f();console.log('PASS',t.n);}catch(e){bad++;console.log('FAIL',t.n,'\n  ',e.message.split('\n').slice(0,6).join(' | '));}}
console.log(`\n${tests.length-bad} passed, ${bad} failed`);process.exit(bad?1:0);
