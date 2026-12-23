// Code.gs v15 (with app v15.12.0): weekly backup of the whole Google Sheet into 8 rotating copies in the owner's Drive.
// Runs the whole Code.gs with fake Google services. Only the spreadsheets, script-trigger and mail permissions the
// project already has are used (no Drive permission), so the live web app keeps working without a new Allow.
const fs=require('fs'),vm=require('vm'),assert=require('assert'),crypto=require('crypto');
const FILE=process.env.GS||require('path').join(__dirname,'..','apps-script','Code.gs');
const src=fs.readFileSync(FILE,'utf8');

// ── fake Google services ──
let _sid=1;
function fakeSheet(name,rows){
  const sh={name,rows,id:_sid++,
    getName:()=>sh.name,setName:n=>{sh.name=n;return sh;},getSheetId:()=>sh.id,
    getLastRow:()=>sh.rows.length,getLastColumn:()=>sh.rows.reduce((m,r)=>Math.max(m,r.length),0),
    getDataRange:()=>({getValues:()=>sh.rows.map(r=>r.slice())}),
    getRange:(r,c,nr,nc)=>({getValues:()=>sh.rows.slice(r-1,r-1+nr).map(x=>x.slice(c-1,c-1+nc)),setValues:v=>{v.forEach((row,i)=>{sh.rows[r-1+i]=sh.rows[r-1+i]||[];row.forEach((x,j)=>sh.rows[r-1+i][c-1+j]=x);});}}),
    appendRow:r=>sh.rows.push(r),deleteRows:()=>{},
    copyTo:dest=>{if(sh.failCopy)throw new Error('copy failed');const c=fakeSheet('Copy of '+sh.name,sh.short?sh.rows.slice(0,1).map(r=>r.slice()):sh.rows.map(r=>r.slice()));dest.sheets.push(c);return c;}};
  return sh;
}
function fakeSS(id,name,sheets){
  const ss={id,name,sheets,trashed:false,
    getId:()=>ss.id,getName:()=>ss.name,rename:n=>{ss.name=n;},
    getSheets:()=>ss.sheets.slice(),getSheetByName:n=>ss.sheets.find(s=>s.name===n)||null,
    insertSheet:n=>{if(ss.sheets.some(s=>s.name===n))throw new Error('exists');const s=fakeSheet(n,[]);ss.sheets.push(s);return s;},
    deleteSheet:s=>{if(ss.sheets.length<2)throw new Error('cannot delete the last sheet');ss.sheets=ss.sheets.filter(x=>x!==s);}};
  return ss;
}
function toRows(objs){if(!objs.length)return[];const h=[...new Set(objs.flatMap(o=>Object.keys(o)))];return[h].concat(objs.map(o=>h.map(k=>o[k]===undefined?'':o[k])));}
function makeCtx(data,opts={}){
  const props={},files={},triggers=[],mails=[];let now=opts.now||new Date('2026-12-27T21:30:00Z').getTime(); // 28-Dec 3:00 am India
  const main=fakeSS('MAIN','Vismaad Creations',Object.entries(data).map(([k,v])=>fakeSheet(k,toRows(v))));
  const RealDate=Date;
  class FDate extends RealDate{constructor(...a){if(a.length)super(...a);else super(now);}static now(){return now;}}
  const ctx={
    console,Date:FDate,
    Utilities:{DigestAlgorithm:{SHA_256:'sha256'},Charset:{UTF_8:'utf8'},
      computeDigest:(a,s)=>[...crypto.createHash('sha256').update(String(s),'utf8').digest()].map(b=>b>127?b-256:b),
      getUuid:()=>crypto.randomUUID(),
      formatDate:(d,tz,f)=>{const x=new RealDate(d.getTime()+(tz==='Asia/Kolkata'?330*60000:0)).toISOString();
        if(f==='yyyy-MM-dd')return x.slice(0,10);if(f==='HH:mm')return x.slice(11,16);if(f==="yyyy-MM-dd'T'HH:mm")return x.slice(0,16);return x;}},
    Session:{getScriptTimeZone:()=>'Asia/Kolkata',getEffectiveUser:()=>({getEmail:()=>'owner@example.com'})},
    PropertiesService:{getScriptProperties:()=>({getProperty:k=>props[k]===undefined?null:props[k],setProperty:(k,v)=>{props[k]=String(v);},deleteProperty:k=>{delete props[k];}})},
    SpreadsheetApp:{
      openById:id=>{if(id===ctx.SHEET_ID)return main;const f=files[id];if(!f||f.trashed)throw new Error('No item with the given ID could be found');return f;},
      create:n=>{if(opts.createFails)throw new Error('Drive is full');const id='F'+(Object.keys(files).length+1);const f=fakeSS(id,n,[fakeSheet('Sheet1',[])]);files[id]=f;return f;},
      flush:()=>{}},
    ScriptApp:{WeekDay:{SUNDAY:'SUNDAY'},getProjectTriggers:()=>triggers.slice(),deleteTrigger:t=>{triggers.splice(triggers.indexOf(t),1);},
      newTrigger:h=>{const cfg={h};const b={timeBased:()=>b,onWeekDay:d=>{cfg.day=d;return b;},atHour:x=>{cfg.hour=x;return b;},nearMinute:m=>{cfg.min=m;return b;},inTimezone:z=>{cfg.tz=z;return b;},everyDays:n=>{cfg.every=n;return b;},
        create:()=>{const t={cfg,getHandlerFunction:()=>h};triggers.push(t);return t;}};return b;}},
    LockService:{getScriptLock:()=>({tryLock:()=>!opts.lockBusy,releaseLock:()=>{}}),getUserLock:()=>({tryLock:()=>true,releaseLock:()=>{}})},
    CacheService:{getScriptCache:()=>({get:()=>null,put:()=>{}})},
    ContentService:{MimeType:{JSON:'json',JAVASCRIPT:'js'},createTextOutput:t=>({text:t,setMimeType(m){this.mime=m;return this;}})},
    Logger:{log:()=>{}},
    MailApp:{getRemainingDailyQuota:()=>opts.quota===undefined?100:opts.quota,sendEmail:m=>mails.push(m)},
  };
  vm.createContext(ctx);vm.runInContext(src,ctx);
  ctx.SHEET_ID=vm.runInContext('SHEET_ID',ctx);
  ctx.deviceAllowed=t=>t==='good-token';
  Object.assign(ctx,{_props:props,_files:files,_triggers:triggers,_mails:mails,_main:main,_tick:ms=>{now+=ms;}});
  return ctx;
}
const get=(ctx,p)=>{const out=ctx.doGet({parameter:p});const t=out.text;const m=/^[\w$.]+\((.*)\)$/s.exec(t);return JSON.parse(m?m[1]:t);};
const DATA=()=>({
  Invoices:[{id:'1',invNo:'INV/2026-27/001',custName:'A',grandTotal:'1000'},{id:'2',invNo:'INV/2026-27/002',custName:'B',grandTotal:'2000'}],
  Inventory:[{prodNo:'301',name:'Silk suit',qty:'2'}],
  PayClaims:[{id:'C1',price:'1500'}],
  AllowedEmails:[{email:'owner@example.com'}],
  Settings:[{id:'settings',address:'X'}],
});
const copies=ctx=>Object.values(ctx._files).filter(f=>!f.trashed);
const sameAsMain=(ctx,f)=>{const m=ctx._main.getSheets();assert.deepEqual(f.getSheets().map(s=>s.name).sort(),m.map(s=>s.name).sort(),'same tabs');
  m.forEach(s=>assert.deepEqual(f.getSheetByName(s.name).rows,s.rows,'same rows in '+s.name));};
const DAY=864e5,WEEK=7*DAY;

const tests=[];const T=(n,f)=>tests.push({n,f});

// ── unit ──
T('first backup: one copy with every tab and every row, named with the India date and time',()=>{
  const ctx=makeCtx(DATA());const r=ctx.backupRun();assert.equal(r.ok,true);
  const c=copies(ctx);assert.equal(c.length,1);sameAsMain(ctx,c[0]);
  assert.equal(c[0].name,'Vismaad backup 28-Dec-2026 03:00');
  assert.equal(c[0].getSheetByName('Sheet1'),null,'the empty starter tab is gone');
  const st=JSON.parse(ctx._props.BACKUP_STATE);assert.equal(st.slots.length,1);assert.ok(st.last);assert.equal(st.err,'');});
T('the main sheet itself is never changed by a backup',()=>{
  const ctx=makeCtx(DATA());const before=JSON.stringify(ctx._main.getSheets().map(s=>[s.name,s.rows]));
  ctx.backupRun();ctx._tick(WEEK);ctx.backupRun();assert.equal(JSON.stringify(ctx._main.getSheets().map(s=>[s.name,s.rows])),before);});
T('keeps 8 copies: the 9th and 10th backups write over the oldest copies, newest data inside',()=>{
  const ctx=makeCtx(DATA());
  for(let i=0;i<8;i++){ctx.backupRun();ctx._tick(WEEK);}
  assert.equal(copies(ctx).length,8);const ids=JSON.parse(ctx._props.BACKUP_STATE).slots.map(s=>s.id);
  ctx._main.getSheetByName('Invoices').rows.push(['3','INV/2026-27/003','C','300']);
  ctx.backupRun();
  assert.equal(copies(ctx).length,8,'still 8, no 9th file');
  const st=JSON.parse(ctx._props.BACKUP_STATE);assert.deepEqual(st.slots.map(s=>s.id).sort(),ids.slice().sort(),'same 8 files reused');
  const newest=st.slots.slice().sort((a,b)=>a.at<b.at?1:-1)[0];assert.equal(newest.id,ids[0],'the oldest file was reused');
  sameAsMain(ctx,ctx._files[ids[0]]);assert.equal(ctx._files[ids[0]].getSheetByName('Invoices').rows.length,4);
  ctx._tick(WEEK);ctx.backupRun();const st2=JSON.parse(ctx._props.BACKUP_STATE);
  assert.equal(st2.slots.slice().sort((a,b)=>a.at<b.at?1:-1)[0].id,ids[1],'then the next oldest');});
T('a copy deleted by hand in Drive is replaced by a new one, still 8 at most',()=>{
  const ctx=makeCtx(DATA());for(let i=0;i<8;i++){ctx.backupRun();ctx._tick(WEEK);}
  const st=JSON.parse(ctx._props.BACKUP_STATE);const oldest=st.slots.slice().sort((a,b)=>a.at<b.at?-1:1)[0].id;
  ctx._files[oldest].trashed=true;
  const r=ctx.backupRun();assert.equal(r.ok,true);
  const st2=JSON.parse(ctx._props.BACKUP_STATE);assert.equal(st2.slots.length,8);assert.ok(!st2.slots.some(s=>s.id===oldest));assert.equal(copies(ctx).length,8);});
T('a copy that does not match the sheet (rows missing) is a failure, not a success',()=>{
  const ctx=makeCtx(DATA());ctx._main.getSheetByName('Invoices').short=true;
  assert.throws(()=>ctx.backupRun(),/Invoices/);
  const st=JSON.parse(ctx._props.BACKUP_STATE||'{}');assert.ok(!st.last,'no success recorded');});
T('backupNow: a second tap within 10 minutes does not make another copy',()=>{
  const ctx=makeCtx(DATA());const a=ctx.backupNow();assert.equal(a.ok,true);assert.ok(!a.skipped);
  ctx._tick(5*60000);const b=ctx.backupNow();assert.equal(b.ok,true);assert.equal(b.skipped,true);assert.equal(copies(ctx).length,1);
  ctx._tick(6*60000);const c=ctx.backupNow();assert.ok(!c.skipped);assert.equal(copies(ctx).length,2);});
T('backupNow: a failure is answered in plain words and recorded; the next good backup clears it',()=>{
  const ctx=makeCtx(DATA(),{createFails:true});const r=ctx.backupNow();assert.equal(r.ok,false);assert.match(r.error,/Drive is full/);
  const s=ctx.backupStatus();assert.match(s.err,/Drive is full/);assert.ok(s.errAt);
});
T('a backup already running is not started twice; a run left stuck for over 15 minutes does not block forever',()=>{
  const ctx=makeCtx(DATA());ctx._props.BACKUP_STATE=JSON.stringify({slots:[],running:'2026-12-27T21:29:00.000Z'});
  const r=ctx.backupNow();assert.equal(r.ok,false);assert.match(r.error,/already/i);
  ctx._tick(16*60000);const r2=ctx.backupNow();assert.equal(r2.ok,true);assert.equal(copies(ctx).length,1);
  assert.ok(!JSON.parse(ctx._props.BACKUP_STATE).running,'running mark cleared after the run');});
T('the running mark is cleared even when the copy fails',()=>{
  const ctx=makeCtx(DATA());ctx._main.getSheetByName('Inventory').failCopy=true;
  const r=ctx.backupNow();assert.equal(r.ok,false);assert.ok(!JSON.parse(ctx._props.BACKUP_STATE).running);});
T('backupStatus turns the weekly backup on once: Sunday, 3 am, India time; asking again does not add more',()=>{
  const ctx=makeCtx(DATA());const s=ctx.backupStatus();assert.equal(s.ok,true);assert.equal(s.on,true);
  assert.equal(ctx._triggers.length,1);const c=ctx._triggers[0].cfg;assert.deepEqual([c.h,c.day,c.hour,c.tz],['weeklyBackup','SUNDAY',3,'Asia/Kolkata']);
  ctx.backupStatus();ctx.backupStatus();assert.equal(ctx._triggers.length,1);
  assert.equal(s.last,'');assert.equal(s.count,0);});
T('backupStatus leaves other timers alone (night print email)',()=>{
  const ctx=makeCtx(DATA());ctx.ScriptApp.newTrigger('nightPrintEmail').timeBased().everyDays(1).atHour(7).create();
  ctx.backupStatus();assert.deepEqual(ctx._triggers.map(t=>t.getHandlerFunction()).sort(),['nightPrintEmail','weeklyBackup']);});
T('backupStatus reports the last backup and how many copies are kept',()=>{
  const ctx=makeCtx(DATA());ctx.backupRun();ctx._tick(WEEK);ctx.backupRun();const s=ctx.backupStatus();
  assert.equal(s.count,2);assert.ok(s.last);assert.equal(s.keep,8);assert.equal(s.err,'');});
T('weeklyBackup (the Sunday timer) makes a copy and sends no email when it works',()=>{
  const ctx=makeCtx(DATA());ctx.weeklyBackup();assert.equal(copies(ctx).length,1);assert.equal(ctx._mails.length,0);});
T('weeklyBackup emails the owner when it fails, in plain words',()=>{
  const ctx=makeCtx(DATA(),{createFails:true});ctx.weeklyBackup();assert.equal(ctx._mails.length,1);
  assert.equal(ctx._mails[0].to,'owner@example.com');assert.match(ctx._mails[0].subject,/backup/i);assert.match(ctx._mails[0].body,/Drive is full/);});
T('weeklyBackup failure email is skipped when the day\'s email allowance is almost used (sign-in codes keep priority)',()=>{
  const ctx=makeCtx(DATA(),{createFails:true,quota:3});ctx.weeklyBackup();assert.equal(ctx._mails.length,0);
  assert.match(ctx.backupStatus().err,/Drive is full/,'still recorded for the app');});
T('setupBackup (from the Apps Script editor, if ever needed) turns it on and makes the first copy',()=>{
  const ctx=makeCtx(DATA());const msg=ctx.setupBackup();assert.match(String(msg),/Sunday/);assert.equal(ctx._triggers.length,1);assert.equal(copies(ctx).length,1);});

// ── integration through the web link ──
T('signed-in app: backupStatus and backupNow work through doGet (JSONP)',()=>{
  const ctx=makeCtx(DATA());const s=get(ctx,{action:'backupStatus',t:'good-token',callback:'cb1'});assert.equal(s.ok,true);assert.equal(s.on,true);
  const b=get(ctx,{action:'backupNow',t:'good-token',callback:'cb2'});assert.equal(b.ok,true);assert.ok(b.last);assert.equal(b.count,1);
  const s2=get(ctx,{action:'backupStatus',t:'good-token'});assert.equal(s2.count,1);});
T('existing actions still work (readAll) next to the new ones',()=>{
  const ctx=makeCtx(DATA());const r=get(ctx,{action:'readAll',t:'good-token'});assert.equal(r.ok,true);assert.equal(r.sheets.Invoices.length,2);});

// ── security ──
T('security: no sign-in = no backup and no status (nothing done, nothing told)',()=>{
  const ctx=makeCtx(DATA());
  for(const t of [undefined,'','bad-token','x'.repeat(64)]){
    for(const action of ['backupNow','backupStatus']){const p={action};if(t!==undefined)p.t=t;const out=ctx.doGet({parameter:p});
      const txt=out.text;assert.ok(!/"last"|"count"/.test(txt),action+' leaked with token '+t);}}
  assert.equal(copies(ctx).length,0);assert.equal(ctx._triggers.length,0);});
T('security: the public catalogue path cannot start a backup',()=>{
  const ctx=makeCtx(DATA());const out=ctx.doGet({parameter:{action:'backupNow',sheetId:'ANY'}});assert.equal(copies(ctx).length,0);assert.ok(!/"ok":true,"last"/.test(out.text));});
T('security: backup tabs are not reachable as ordinary sheets (state lives in Script Properties, not a tab)',()=>{
  const ctx=makeCtx(DATA());ctx.backupRun();assert.equal(ctx._main.getSheetByName('BACKUP_STATE'),null);
  const r=get(ctx,{action:'read',sheet:'BACKUP_STATE',t:'good-token'});assert.deepEqual(r.rows||[],[]);});
T('security: a hostile tab name in the sheet is copied as text, never run (names kept exactly)',()=>{
  const d=DATA();d['<img src=x onerror=alert(1)>']=[{id:'1'}];const ctx=makeCtx(d);ctx.backupRun();
  assert.ok(copies(ctx)[0].getSheetByName('<img src=x onerror=alert(1)>'));});
T('security: the status answer carries no file ids or links (nothing to open the copies from outside)',()=>{
  const ctx=makeCtx(DATA());ctx.backupRun();const s=get(ctx,{action:'backupStatus',t:'good-token'});
  const txt=JSON.stringify(s);Object.keys(ctx._files).forEach(id=>assert.ok(!txt.includes('"'+id+'"'),'file id leaked'));assert.ok(!/docs\.google|drive\.google/.test(txt));});
T('security: callback name is still checked (no code in the JSONP wrapper)',()=>{
  const ctx=makeCtx(DATA());const out=ctx.doGet({parameter:{action:'backupStatus',t:'good-token',callback:'alert(1);x'}});assert.ok(!out.text.startsWith('alert'));});

let pass=0,fail=0;
for(const t of tests){try{t.f();pass++;console.log('PASS',t.n);}catch(e){fail++;console.log('FAIL',t.n,'\n   ',e.message);}}
console.log(`\n${pass} passed, ${fail} failed`);process.exit(fail?1:0);
