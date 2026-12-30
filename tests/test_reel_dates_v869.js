// v15.69.0: reel / story dates between two devices. Made-up data only. Two pages share one fake sheet.
const {makeBackend,openApp,waitIdle,writes,writtenIds}=require('./harness');const assert=require('assert');
const iso=ms=>new Date(ms).toISOString(),T0=iso(Date.now()-3*864e5),T1=iso(Date.now()-2*864e5),T2=iso(Date.now()-864e5);
const LINK='https://www.instagram.com/reel/TESTabc123/';
const LONG='Thu Dec 10 2026 00:00:00 GMT+0530 (India Standard Time)'; // the sheet hands dates back as long text
const prod=(x={})=>({prodNo:301,name:'Suit 301',qty:5,qtyOriginal:5,qtySold:0,sellPrice:1500,cost:1100,dateAdded:'2026-12-01',dateReel:'',dateStory1:'',dateStory2:'',reelUrl:'',variants:[],linkedProducts:[],linkedInvoices:[],updatedAt:T0,...x});
const row=x=>({...prod(x),variants:'[]',linkedProducts:'[]',linkedInvoices:'[]'});
const seed=(p,x={})=>({vc_stk:[p],vc_last_sync_time:Date.now()-3600e3,...x});
const open=async(be,p,x)=>{const g=await openApp(be,seed(p,x));await g.waitForTimeout(1200);await waitIdle(g,60000);return g;};
const sync=async p=>{await p.evaluate(()=>syncAll(true));await waitIdle(p,60000);await p.waitForTimeout(200);};
const get=p=>p.evaluate(()=>{const x=inventory.find(i=>+i.prodNo===301);return{r:x.dateReel,s1:x.dateStory1,s2:x.dateStory2,u:x.reelUrl,t:x.updatedAt,a:x.dateAdded,q:x.qty};});
const sheet=be=>be.sheets.Inventory.find(r=>String(r.prodNo)==='301');
const tests=[];const T=(n,f)=>tests.push({n,f});
// one device: its own copy, the sheet's copy, then the check
const one=(n,loc,rem,f,x)=>T(n,async()=>{const be=makeBackend();be.sheets.Inventory=[row(rem)];const p=await open(be,prod(loc),x);try{await f(p,be);assert.deepEqual(p.errors,[]);}finally{await p.close2();}});

one('unit: the first copy\'s date wins, else the second\'s; text that is no date never counts',{},{},async p=>{
  const r=await p.evaluate(()=>[vcPostDates({dateReel:'2026-12-05'},{dateReel:'2026-11-01',dateStory1:'2026-11-11'}),vcPostDates({dateReel:'<img src=x>',dateStory1:null,dateStory2:'hello'},{dateReel:undefined,dateStory2:'2026-12-09'}),vcPostDates({},{})]);
  assert.deepEqual(r,[{dateReel:'2026-12-05',dateStory1:'2026-11-11',dateStory2:''},{dateReel:'',dateStory1:'',dateStory2:'2026-12-09'},{dateReel:'',dateStory1:'',dateStory2:''}]);});
one('sheet newer: blank dates here are filled (long sheet text too), link comes, date received stays',{},{updatedAt:T1,dateReel:LONG,dateStory1:'2026-12-20',dateStory2:'2026-12-28',reelUrl:LINK},async p=>{
  const g=await get(p);assert.deepEqual([g.r,g.s1,g.s2,g.u,g.a],['2026-12-10','2026-12-20','2026-12-28',LINK,'2026-12-01']);});
one('sheet newer with a different date: the newer date wins',{dateReel:'2026-12-02'},{updatedAt:T1,dateReel:'2026-12-10'},async p=>assert.equal((await get(p)).r,'2026-12-10'));
one('sheet newer but blank: the dates kept here survive',{dateReel:'2026-12-02',dateStory1:'2026-12-12',dateStory2:'2026-12-27'},{updatedAt:T1,qty:3},async p=>{
  const g=await get(p);assert.deepEqual([g.r,g.s1,g.s2,g.q],['2026-12-02','2026-12-12','2026-12-27',3]);});
one('same edit time: blanks here are filled, edit time not touched, nothing uploaded',{updatedAt:T1},{updatedAt:T1,dateReel:'2026-12-10',dateStory1:'2026-12-20',reelUrl:LINK},async(p,be)=>{
  const g=await get(p);assert.deepEqual([g.r,g.s1,g.s2,g.u,g.t],['2026-12-10','2026-12-20','',LINK,T1]);assert.ok(!writtenIds(be).includes('301'));
  const s=await p.evaluate(()=>lsGet('vc_stk',[]).find(x=>+x.prodNo===301).dateReel);assert.equal(s,'2026-12-10','saved on the device');});
one('same edit time: a date and link already here are not replaced',{updatedAt:T1,dateReel:'2026-12-02',reelUrl:LINK},{updatedAt:T1,dateReel:'2026-12-10',reelUrl:LINK+'x'},async p=>{const g=await get(p);assert.deepEqual([g.r,g.u],['2026-12-02',LINK]);});
one('this device newer: nothing here is changed',{updatedAt:T2,qty:4},{updatedAt:T1,dateReel:'2026-12-10'},async p=>{const g=await get(p);assert.deepEqual([g.r,g.q,g.t],['',4,T2]);});
one('security: code typed in a date cell is not kept and does not run',{},{updatedAt:T1,dateReel:'<img src=x onerror=window.__pwn=1>',dateStory1:'9999999'},async p=>{
  await p.evaluate(()=>showPage('inventory'));await p.waitForTimeout(400);const g=await get(p);assert.equal(g.r,'');assert.equal(await p.evaluate(()=>window.__pwn),undefined);});
one('emptying a date box and saving keeps the old date (as before)',{updatedAt:T1,dateReel:'2026-12-10'},{updatedAt:T1,dateReel:'2026-12-10'},async(p,be)=>{
  await p.evaluate(()=>{openInvEdit(301);document.getElementById('iem-date-reel').value='';saveInvEdit();});await p.waitForTimeout(500);
  assert.equal((await get(p)).r,'2026-12-10');assert.equal(sheet(be).dateReel,'2026-12-10');});

T('first sync after the update reads everything once, even when quick sync was already running today',async()=>{
  const be=makeBackend();be.sheets.Inventory=[row({updatedAt:T1,dateReel:'2026-12-10'})];const asks=[];const og=be.handleGet;
  be.handleGet=u=>{const q=new URL(u).searchParams;if(q.get('action')!=='readAll')return og(u);const since=q.get('since')||'';asks.push(since);
    return{status:200,body:q.get('callback')+'('+JSON.stringify({ok:true,now:iso(Date.now()),delta:!!since,sheets:since?{Settings:be.sheets.Settings}:be.sheets})+')'};};
  const day=new Date(Date.now()+19800000).toISOString().slice(0,10),now=iso(Date.now()-600e3);
  const p=await openApp(be,seed(prod({updatedAt:T1})),{});try{await p.waitForTimeout(1200);await waitIdle(p,60000);
    // put the device in the state of one that synced today on the old version
    await p.evaluate(([now])=>{localStorage.removeItem('vc_postdates_v1');lsSet('vc_qs_cur',{main:{now,day:today(),full:now}});const x=inventory.find(i=>+i.prodNo===301);x.dateReel='';saveStk();},[now]);
    asks.length=0;await sync(p);assert.equal(asks[0],'','whole read');assert.equal((await get(p)).r,'2026-12-10');
    await sync(p);assert.ok(asks[1],'quick again after that');assert.deepEqual(p.errors,[]);}finally{await p.close2();}});

const two=(n,f,x={})=>T(n,async()=>{const be=makeBackend();be.sheets.Inventory=[row(x)];const A=await open(be,prod(x)),B=await open(be,prod(x));
  try{await f(A,B,be);assert.deepEqual([...A.errors,...B.errors],[]);}finally{await A.close2();await B.close2();}});
two('two devices: date and link set on A, a real sale on B, the date stays on A, B and the sheet',async(A,B,be)=>{
  await A.evaluate(u=>{openInvEdit(301);document.getElementById('iem-date-reel').value='2026-12-10';document.getElementById('iem-reel-url').value=u;saveInvEdit();},LINK);
  await A.waitForTimeout(600);assert.equal(sheet(be).dateReel,'2026-12-10');
  await sync(B);assert.equal((await get(B)).r,'2026-12-10','B took the date');
  const n=await B.evaluate(async()=>{const n=invoices.length;S.gstin='03AAAAA0000A1Z5';document.getElementById('c-name').value='Test Buyer';document.getElementById('c-state').value='Punjab';
    Object.assign(items[0],{prodNo:301,name:'Suit 301',qty:1,unitPrice:1500});_invSyncedThisSession=true;_payAsk=async()=>true;window.vcPayGate=async()=>null;window.vcCpnGate=async()=>true;await generateInvoice();return invoices.length-n;});
  assert.equal(n,1,'the bill was made');await B.waitForTimeout(800);
  assert.deepEqual([sheet(be).dateReel,sheet(be).reelUrl,+sheet(be).qty],['2026-12-10',LINK,4]);
  await sync(A);const a=await get(A);assert.deepEqual([a.r,a.u,a.q],['2026-12-10',LINK,4]);});
two('two devices: story dates marked with the Mark posted window reach the other device and survive its save',async(A,B,be)=>{
  await A.evaluate(()=>{for(const [f,d] of [['dateStory1','2026-12-21'],['dateStory2','2026-12-29']]){markPosted(301,f);document.getElementById('mp-date').value=d;confirmMarkPosted();}});
  await A.waitForTimeout(600);await sync(B);
  await B.evaluate(()=>{openInvEdit(301);document.getElementById('iem-notes').value='note';saveInvEdit();});await B.waitForTimeout(600);
  assert.deepEqual([sheet(be).dateStory1,sheet(be).dateStory2,sheet(be).notes],['2026-12-21','2026-12-29','note']);},{dateReel:'2026-12-10'});

(async()=>{let pass=0,fail=0;for(const t of tests){try{await t.f();pass++;console.log('PASS',t.n);}catch(e){fail++;console.log('FAIL',t.n,'\n   ',String(e.message).split('\n').slice(0,14).join(' | '));}}
  console.log(`\n${pass} passed, ${fail} failed`);process.exit(fail?1:0);})();
