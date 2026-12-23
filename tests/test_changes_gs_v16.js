// Code.gs v16 (with app v15.13.0): "changes only" reads. Every saved row gets the sheet's own time (srvUpdatedAt);
// readAll and the new changes action can return only rows saved after a given time. Runs the whole Code.gs with fakes.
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

// ── unit ──
T('every saved row gets the sheet\'s own time (srvUpdatedAt), whatever the device sent',()=>{
  const ctx=makeCtx(DATA());write(ctx,'Invoices',[{id:'3',invNo:'INV/003',srvUpdatedAt:'2099-01-01T00:00:00.000Z'}]);
  const r=get(ctx,{action:'read',sheet:'Invoices'}).rows.find(x=>x.id==='3');assert.equal(r.srvUpdatedAt,ctx._now(),'device cannot set it');});
T('an updated row gets a new sheet time; other rows keep theirs',()=>{
  const ctx=makeCtx(DATA());write(ctx,'Invoices',[{id:'3',invNo:'A'},{id:'4',invNo:'B'}]);const t1=ctx._now();ctx._tick(60000);
  write(ctx,'Invoices',[{id:'3',invNo:'A2'}]);const rows=get(ctx,{action:'read',sheet:'Invoices'}).rows;
  assert.equal(rows.find(x=>x.id==='3').srvUpdatedAt,ctx._now());assert.equal(rows.find(x=>x.id==='4').srvUpdatedAt,t1);});
T('the sheet time column is kept as text (so Google Sheets cannot turn it into a date)',()=>{
  const ctx=makeCtx(DATA());write(ctx,'Invoices',[{id:'3'}]);const sh=ctx._sheets.Invoices;const col=sh.rows[0].indexOf('srvUpdatedAt')+1;assert.ok(col>0);assert.equal(sh.fmt[col],'@');});
T('POST saves (doPost) are stamped too',()=>{
  const ctx=makeCtx(DATA());const r=post(ctx,{action:'write',sheet:'Inventory',data:{prodNo:'302',name:'New'}});assert.equal(r.ok,true);
  assert.equal(get(ctx,{action:'read',sheet:'Inventory'}).rows.find(x=>x.prodNo==='302').srvUpdatedAt,ctx._now());});
T('bank SMS rows (smsIn path through upsertRecords) are stamped',()=>{
  const ctx=makeCtx(DATA());ctx.upsertRecords('BankAlerts',[{id:'U1',utr:'1',amount:'10'}]);assert.ok(get(ctx,{action:'read',sheet:'BankAlerts'}).rows[0].srvUpdatedAt);});

// ── readAll ──
T('readAll without since: every row, plus the sheet\'s time now',()=>{
  const ctx=makeCtx(DATA());const r=get(ctx,{action:'readAll'});assert.equal(r.ok,true);assert.equal(r.now,ctx._now());assert.equal(r.delta,false);
  assert.deepEqual(ids(r.sheets.Invoices),['1','2']);assert.ok(r.sheets.PayClaims);});
T('readAll with since: only rows saved after it; old rows without a sheet time are left out',()=>{
  const ctx=makeCtx(DATA());const since=ctx._now();ctx._tick(1000);write(ctx,'Invoices',[{id:'2',invNo:'INV/002 edited'}]);write(ctx,'Inventory',[{prodNo:'305',name:'N'}]);
  const r=get(ctx,{action:'readAll',since});assert.equal(r.delta,true);assert.deepEqual(ids(r.sheets.Invoices),['2']);assert.deepEqual(ids(r.sheets.Inventory),['305']);assert.deepEqual(r.sheets.Tracking,[]);});
T('readAll with since: Settings, PopupState and DeletedIds always come whole (small, and needed whole)',()=>{
  const ctx=makeCtx(DATA());const r=get(ctx,{action:'readAll',since:ctx._now()});
  assert.equal(r.sheets.Settings.length,1);assert.equal(r.sheets.PopupState.length,1);assert.equal(r.sheets.DeletedIds.length,1);});
T('readAll: a row saved exactly at since is not sent again; one saved 1 ms later is',()=>{
  const ctx=makeCtx(DATA());write(ctx,'Invoices',[{id:'5'}]);const t=ctx._now();ctx._tick(1);write(ctx,'Invoices',[{id:'6'}]);
  assert.deepEqual(ids(get(ctx,{action:'readAll',since:t}).sheets.Invoices),['6']);});
T('readAll: a bad or future since is ignored (whole sheet returned, delta false) so the app can never miss rows',()=>{
  const ctx=makeCtx(DATA());for(const s of ['yesterday','2026-13-45T00:00:00Z','2099-01-01T00:00:00.000Z','<script>','1e999']){
    const r=get(ctx,{action:'readAll',since:s});assert.equal(r.delta,false,s);assert.equal(r.sheets.Invoices.length,2,s);}});
T('readAll: a sheet time stored as a date by hand is still compared correctly',()=>{
  const ctx=makeCtx(DATA());const sh=ctx._sheets.Invoices;sh.rows[0].push('srvUpdatedAt');sh.rows[1].push(new Date('2026-12-23T07:00:00.000Z'));
  ctx._tick(2*3600e3);const r=get(ctx,{action:'readAll',since:'2026-12-23T06:30:00.000Z'});assert.deepEqual(ids(r.sheets.Invoices),['1']);});

// ── changes action ──
T('changes: named tabs only, rows after since, sheet time now',()=>{
  const ctx=makeCtx(DATA());const since=ctx._now();ctx._tick(5000);write(ctx,'Coupons',[{id:'K2',code:'VC-50-WXYZ'}]);write(ctx,'PayClaims',[{id:'C2',price:'900'}]);
  const r=get(ctx,{action:'changes',tabs:'PayClaims,PayRecs,BankAlerts',since});assert.equal(r.ok,true);assert.equal(r.full,false);assert.equal(r.now,ctx._now());
  assert.deepEqual(Object.keys(r.sheets).sort(),['BankAlerts','PayClaims','PayRecs']);assert.deepEqual(ids(r.sheets.PayClaims),['C2']);assert.deepEqual(r.sheets.BankAlerts,[]);});
T('changes without since: whole tabs (full=true)',()=>{
  const ctx=makeCtx(DATA());const r=get(ctx,{action:'changes',tabs:'Coupons,PayClaims'});assert.equal(r.full,true);assert.equal(r.sheets.Coupons.length,1);assert.equal(r.sheets.PayClaims.length,1);});
T('changes: a tab that does not exist yet answers an empty list',()=>{
  const ctx=makeCtx(DATA());const r=get(ctx,{action:'changes',tabs:'Reels'});assert.equal(r.ok,true);assert.deepEqual(r.sheets.Reels,[]);});
T('changes: repeated tab names are read once',()=>{
  const ctx=makeCtx(DATA());const r=get(ctx,{action:'changes',tabs:'Coupons,Coupons,Coupons'});assert.deepEqual(Object.keys(r.sheets),['Coupons']);});

// ── integration: a device keeping up with another one ──
T('two devices: B follows A\'s saves with changes-only reads, using the 5-minute overlap, and gets each change',()=>{
  const ctx=makeCtx(DATA());let cur=get(ctx,{action:'readAll'}).now;const got={};
  const pull=()=>{const since=new Date(new Date(cur).getTime()-5*60000).toISOString();const r=get(ctx,{action:'readAll',since});cur=r.now;r.sheets.Invoices.forEach(x=>got[x.id]=x.invNo);};
  for(let i=0;i<6;i++){ctx._tick(40000);write(ctx,'Invoices',[{id:'N'+i,invNo:'INV/1'+i}]);if(i%2)pull();}
  ctx._tick(1000);pull();for(let i=0;i<6;i++)assert.equal(got['N'+i],'INV/1'+i);});

// ── security ──
T('security: no sign-in = no rows (readAll since and changes)',()=>{
  const ctx=makeCtx(DATA());for(const p of [{action:'changes',tabs:'Invoices'},{action:'readAll',since:'2026-01-01T00:00:00.000Z'}]){
    for(const t of ['','bad']){const out=ctx.doGet({parameter:Object.assign({},p,{t})}).text;assert.ok(!/INV\/001|"rows"|"sheets"/.test(out),JSON.stringify(p)+t);}}});
T('security: sign-in tabs (AllowedEmails, Devices) can never be read through changes',()=>{
  const ctx=makeCtx(DATA());for(const tabs of ['AllowedEmails','Devices','devices',' AllowedEmails ','Invoices,Devices']){
    const r=get(ctx,{action:'changes',tabs});assert.ok(!JSON.stringify(r).includes('o@x.com'),tabs);assert.ok(r.error,tabs);}});
T('security: odd tab names are refused (no making strange tabs from outside)',()=>{
  const ctx=makeCtx(DATA());const before=Object.keys(ctx._sheets).length;
  for(const tabs of ['<img src=x>','a'.repeat(200),'Invoices;Inventory','../x','=HYPERLINK("x")','']){const r=get(ctx,{action:'changes',tabs});assert.ok(r.error,tabs);}
  assert.equal(Object.keys(ctx._sheets).length,before,'no tab was made');});
T('security: at most 20 tabs in one call',()=>{
  const ctx=makeCtx(DATA());const tabs=Array.from({length:21},(_,i)=>'T'+i).join(',');assert.ok(get(ctx,{action:'changes',tabs}).error);});
T('security: existing actions are unchanged (read still refuses sign-in tabs; backup still answers)',()=>{
  const ctx=makeCtx(DATA());assert.ok(get(ctx,{action:'read',sheet:'Devices'}).error);assert.equal(get(ctx,{action:'readAll'}).sheets.Devices,undefined);});

let pass=0,fail=0;
for(const t of tests){try{t.f();pass++;console.log('PASS',t.n);}catch(e){fail++;console.log('FAIL',t.n,'\n   ',e.message);}}
console.log(`\n${pass} passed, ${fail} failed`);process.exit(fail?1:0);
