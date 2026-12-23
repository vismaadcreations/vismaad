// v15.13.0: quick sync (only changed rows) + one request for payments and for the 12 extra tabs. Code.gs v16 fake.
const {makeBackend,openApp,waitIdle,writes,writtenIds}=require('./harness');const assert=require('assert');
const NOW=Date.now(),iso=ms=>new Date(ms).toISOString(),OLD=iso(NOW-3*864e5);
const PH={width:390,height:844},SM={width:360,height:600},LP={width:1366,height:720};
const inv=(n,x={})=>({id:'inv'+n,invNo:'INV/2026-27/'+String(n).padStart(3,'0'),invDate:'2026-12-05',custName:'Cust '+n,grandTotal:1000,itemsArr:[],invUpdatedAt:OLD,invoiceStatus:'Active',...x});
const prod=(n,x={})=>({prodNo:String(n),name:'Suit '+n,qty:2,qtyOriginal:2,sellPrice:1500,cost:1100,updatedAt:OLD,...x});
// Code.gs v16 on top of the harness backend. opts.old = Code.gs before v16 (no since, no now, no changes action).
function qsBackend(opts={}){
  const be=makeBackend(opts.be||{});be.calls=[];be.old=!!opts.old;
  const stamp=()=>new Date().toISOString();
  const ow=be.write;be.write=(sheet,recs,action)=>ow(sheet,be.old?recs:recs.map(r=>({...r,srvUpdatedAt:stamp()})),action);
  const after=(rows,since)=>{const t=Date.parse(since);return(rows||[]).filter(r=>Date.parse(r.srvUpdatedAt||'')>t);};
  const WHOLE=['Settings','PopupState','DeletedIds'];
  const og=be.handleGet;
  be.handleGet=url=>{const u=new URL(url);const p=Object.fromEntries(u.searchParams);const cb=p.callback;
    if(p.action==='readAll'||p.action==='changes'||p.action==='read')be.calls.push({a:p.action,since:p.since||'',tabs:p.tabs||p.sheet||''});
    if(be.old){if(p.action==='changes')return{status:200,body:cb+'('+JSON.stringify({error:'Unknown action: changes'})+')'};return og(url);}
    const now=stamp(),since=/^\d{4}-\d{2}-\d{2}T[\d:.]+Z$/.test(p.since||'')&&Date.parse(p.since)<=Date.now()+60000?p.since:'';
    if(p.action==='readAll'){const sheets={};for(const [k,v] of Object.entries(be.sheets))sheets[k]=since&&!WHOLE.includes(k)?after(v,since):v;
      if(be.nowOverride)return{status:200,body:cb+'('+JSON.stringify({ok:true,sheets,now:be.nowOverride,delta:!!since})+')'};
      return{status:200,body:cb+'('+JSON.stringify({ok:true,sheets,now,delta:!!since})+')'};}
    if(p.action==='changes'){be.log.push({method:'GET',action:'changes',url});const sheets={};for(const t of String(p.tabs||'').split(','))sheets[t]=since?after(be.sheets[t],since):(be.sheets[t]||[]);
      return{status:200,body:cb+'('+JSON.stringify({ok:true,sheets,now,full:!since})+')'};}
    return og(url);};
  return be;
}
// a change made on "another device": straight into the fake sheet with the sheet's time
const remote=(be,sheet,rec,key='id')=>{const arr=be.sheets[sheet]=be.sheets[sheet]||[];const r={...rec,srvUpdatedAt:new Date().toISOString()};const i=arr.findIndex(x=>String(x[key])===String(rec[key]));if(i>=0)arr[i]=r;else arr.push(r);};
const SEED=()=>({vc_inv:[inv(1),inv(2)],vc_stk:[prod(301)],vc_last_sync_time:NOW-3600e3});
const tests=[];const T=(n,f)=>tests.push({n,f});
async function start(be,seed=SEED(),vp=PH,hooks={}){be.sheets.Invoices=be.sheets.Invoices||[inv(1),inv(2)];be.sheets.Inventory=be.sheets.Inventory||[prod(301)];
  const page=await openApp(be,seed,hooks);await page.setViewportSize(vp);await page.waitForTimeout(1500);await waitIdle(page,60000);return page;}
const sync=async p=>{await p.evaluate(()=>syncAll(true));await waitIdle(p,60000);await p.waitForTimeout(300);};
const reads=(be,a)=>be.calls.filter(c=>c.a===a);
const lastRA=be=>reads(be,'readAll').slice(-1)[0];
const with_=(n,f,o={})=>T(n,async()=>{const be=qsBackend(o);const p=await start(be,o.seed?o.seed():SEED(),o.vp||PH,o.hooks||{});try{await f(p,be);assert.deepEqual(p.errors,[])}finally{await p.close2()}});

// ── unit ──
with_('unit: qsSince gives nothing before the first full read, then the sheet time less 5 minutes',async p=>{
  const r=await p.evaluate(()=>{localStorage.removeItem('vc_qs_cur');const a=qsSince('main');_qsSet('main','2026-12-23T10:00:00.000Z',true);const b=qsSince('main');return[a,b];});
  assert.equal(r[0],'');assert.equal(r[1],'2026-12-23T09:55:00.000Z');});
with_('unit: a new day, quick sync off, or a strange sheet time all mean a whole read',async p=>{
  const r=await p.evaluate(()=>{const out=[];_qsSet('main','2026-12-23T10:00:00.000Z',true);const c=JSON.parse(localStorage.getItem('vc_qs_cur'));c.main.day='2000-01-01';localStorage.setItem('vc_qs_cur',JSON.stringify(c));out.push(qsSince('main'));
    _qsSet('main','2026-12-23T10:00:00.000Z',true);localStorage.setItem('vc_qs_off',JSON.stringify({at:Date.now(),n:1}));out.push(qsSince('main'));localStorage.removeItem('vc_qs_off');
    for(const bad of ['<img src=x>','2099-01-01T00:00:00.000Z','',null,12345])out.push(String(_qsSet('main',bad,true)));return out;});
  assert.deepEqual(r,['','','false','false','false','false','false']);});

// ── integration ──
with_('first sync reads everything; the next sync asks only for changes (5-minute overlap)',async(p,be)=>{
  assert.equal(reads(be,'readAll')[0].since,'');be.calls.length=0;await sync(p);
  const s=lastRA(be).since;assert.ok(s,'since sent');assert.ok(Math.abs(Date.parse(s)-(Date.now()-5*60000))<120000,s);});
with_('changes made on another device arrive through a quick sync (bill edit, new product, delivered parcel, message log)',async(p,be)=>{
  await sync(p);
  remote(be,'Invoices',inv(2,{custName:'Edited elsewhere',invUpdatedAt:iso(Date.now())}));
  remote(be,'Inventory',prod(302,{name:'New elsewhere',updatedAt:iso(Date.now())}),'prodNo');
  remote(be,'Tracking',{id:'EA111111111IN',status:'Delivered',updatedAt:iso(Date.now())});
  remote(be,'MessageLog',{id:'9876543210_delivery_review_inv1_2026',phone:'9876543210',type:'delivery_review_inv1',year:2026,sentDate:'2026-12-23',updatedAt:iso(Date.now())});
  await sync(p);assert.ok(lastRA(be).since,'was a quick sync');
  const r=await p.evaluate(()=>({n:invoices.find(i=>i.id==='inv2').custName,p:!!inventory.find(x=>String(x.prodNo)==='302'),t:(trackingData.EA111111111IN||{}).status,m:msgLog.some(l=>l.type==='delivery_review_inv1')}));
  assert.deepEqual(r,{n:'Edited elsewhere',p:true,t:'Delivered',m:true});});
with_('a quick sync does not upload everything the reply leaves out (tracking and message log stay put)',async(p,be)=>{
  await p.evaluate(()=>{trackingData.EA222222222IN={status:'In Transit',updatedAt:new Date(Date.now()-864e5).toISOString()};saveTracking();msgLog.push({phone:'9000000001',type:'festival_x',year:2026,sentDate:'2026-12-01',updatedAt:new Date(Date.now()-864e5).toISOString()});saveMsgLog();});
  await sync(p); // full? no: second sync of the day is quick
  be.log.length=0;await sync(p);assert.ok(lastRA(be).since);
  const w=writes(be).filter(l=>l.sheet==='Tracking'||l.sheet==='MessageLog');assert.equal(w.length,0,JSON.stringify(w.map(x=>x.sheet)));});
with_('the daily whole read still puts back what the sheet is missing (tracking reconcile)',async(p,be)=>{
  await p.evaluate(()=>{trackingData.EA333333333IN={status:'In Transit',updatedAt:new Date(Date.now()-864e5).toISOString()};saveTracking();
    const c=JSON.parse(localStorage.getItem('vc_qs_cur'));c.main.day='2000-01-01';localStorage.setItem('vc_qs_cur',JSON.stringify(c));});
  be.log.length=0;await sync(p);assert.equal(lastRA(be).since,'','first sync of a new day is whole');
  assert.ok(writtenIds(be).includes('EA333333333IN'),'missing tracking record uploaded');});
with_('Full sync button: reads everything now, and the card says when the last full read was',async(p,be)=>{
  await p.evaluate(()=>showPage('more',document.getElementById('bnav-more')));await p.waitForSelector('#vc-qs-full');be.calls.length=0;
  await p.click('#vc-qs-full');await p.waitForTimeout(500);await waitIdle(p,60000);assert.equal(lastRA(be).since,'');
  await p.waitForFunction(()=>/Quick/.test(document.getElementById('sync-info-rows').innerText));});
with_('old Code.gs (no since, no now, no changes action): every sync reads everything and nothing breaks',async(p,be)=>{
  await sync(p);await sync(p);assert.ok(reads(be,'readAll').length>=2);
  remote(be,'Invoices',inv(1,{custName:'Still arrives',invUpdatedAt:iso(Date.now())}));await sync(p);
  assert.equal(await p.evaluate(()=>invoices.find(i=>i.id==='inv1').custName),'Still arrives');
  assert.equal(await p.evaluate(()=>localStorage.getItem('vc_qs_cur')),null,'no cursor kept');
  be.calls.length=0;await p.evaluate(()=>vcPayPull(true));assert.ok(reads(be,'read').some(c=>c.tabs==='PayClaims'),'payments fall back to one read per tab');},{old:true});
with_('payments: one request for the three payment tabs; after the first, only changes; a new claim made elsewhere arrives',async(p,be)=>{
  be.calls.length=0;await p.evaluate(()=>vcPayPull(true));await p.evaluate(()=>vcPayPull(true));
  const ch=reads(be,'changes').filter(c=>/PayClaims/.test(c.tabs));assert.equal(reads(be,'read').filter(c=>/^Pay|^Bank/.test(c.tabs)).length,0,'no single-tab reads');
  assert.ok(ch.length>=2);assert.equal(ch[0].tabs.split(',').sort().join(),'BankAlerts,PayClaims,PayRecs');assert.ok(ch[ch.length-1].since,'second check is changes only');
  remote(be,'PayClaims',{id:'cX',price:999,qrAmt:998.97,status:'waiting',phone:'',at:iso(Date.now()),updatedAt:iso(Date.now())});
  await p.evaluate(()=>vcPayPull(true));assert.ok(await p.evaluate(()=>payClaims.some(c=>c.id==='cX')));});
with_('extra tabs (coupons, sales book, logs...): one request instead of one per tab; a new coupon made elsewhere arrives',async(p,be)=>{
  be.calls.length=0;await p.evaluate(()=>vcxPull(true));
  const ch=reads(be,'changes').filter(c=>/Coupons/.test(c.tabs));assert.equal(ch.length,1);assert.ok(/SalesBook/.test(ch[0].tabs)&&/InvoiceLog/.test(ch[0].tabs));
  assert.equal(reads(be,'read').filter(c=>['Coupons','SalesBook','InvoiceLog','DebitNotes','OrderSlips'].includes(c.tabs)).length,0);
  remote(be,'Coupons',{id:'K9',code:'VC-50-QQQQ',amount:50,status:'active',phone:'9876500000',updatedAt:iso(Date.now())});
  await p.evaluate(()=>vcxPull(true));assert.ok(await p.evaluate(()=>coupons.some(c=>c.id==='K9')));
  assert.ok(reads(be,'changes').slice(-1)[0].since,'second pull is changes only');});
with_('Sales Book with older years trimmed on this phone reads the Sales Book whole (old years are needed)',async(p,be)=>{
  await p.evaluate(()=>vcxPull(true));be.calls.length=0;
  await p.evaluate(()=>{localStorage.setItem('vc_sb_trimmed','true');_vcxFullLoaded=false;showSubPage('salesbook');});await p.waitForTimeout(1500);
  assert.ok(reads(be,'changes').some(c=>/SalesBook/.test(c.tabs)&&!c.since),'whole read for the Sales Book');});
with_('safety net: if a whole read finds a change the quick syncs missed, quick sync switches itself off and says so',async(p,be)=>{
  await sync(p); // quick
  // a change the quick syncs "missed": inside the covered time but never delivered (we hide it from the delta)
  const hidden=inv(1,{custName:'Missed',invUpdatedAt:iso(Date.now()),srvUpdatedAt:iso(Date.now()-60*60000)});
  await p.evaluate(()=>{const c=JSON.parse(localStorage.getItem('vc_qs_cur'));c.main.full=new Date(Date.now()-3*3600e3).toISOString();c.main.day='2000-01-01';localStorage.setItem('vc_qs_cur',JSON.stringify(c));});
  be.sheets.Invoices=be.sheets.Invoices.map(r=>r.id==='inv1'?hidden:r);
  await sync(p);assert.ok(await p.evaluate(()=>!!localStorage.getItem('vc_qs_off')));
  assert.equal(await p.evaluate(()=>invoices.find(i=>i.id==='inv1').custName),'Missed','the whole read still brought it in');
  be.calls.length=0;await sync(p);assert.equal(lastRA(be).since,'','from now on every sync is whole');
  await p.evaluate(()=>showPage('more',document.getElementById('bnav-more')));assert.match(await p.innerText('#sync-info-rows'),/Quick sync is off/);});
with_('no false alarm: rows typed by hand (no sheet time) and rows already here do not switch quick sync off',async(p,be)=>{
  await sync(p);
  be.sheets.Invoices.push(inv(7,{custName:'Typed by hand',invUpdatedAt:iso(Date.now())})); // no srvUpdatedAt
  await p.evaluate(()=>{const c=JSON.parse(localStorage.getItem('vc_qs_cur'));c.main.day='2000-01-01';localStorage.setItem('vc_qs_cur',JSON.stringify(c));});
  await sync(p);assert.equal(await p.evaluate(()=>localStorage.getItem('vc_qs_off')),null);assert.ok(await p.evaluate(()=>invoices.some(i=>i.id==='inv7')));});

// ── phone and computer sizes ──
for(const [l,vp] of [['phone',PH],['small phone',SM],['laptop',LP]])
  with_('sync card fits on '+l+'; Full sync button full height for that screen',async(p,be)=>{await p.evaluate(()=>showPage('more',document.getElementById('bnav-more')));
    await p.locator('#vc-qs-full').scrollIntoViewIfNeeded();const b=await p.locator('#vc-qs-full').boundingBox();assert.ok(b.height>=(vp===LP?36:44),'h '+b.height);
    assert.ok(await p.evaluate(()=>document.getElementById('scroll-area').scrollWidth<=document.getElementById('scroll-area').clientWidth+1));},{vp});

// ── security ──
with_('security: a strange sheet time in the reply (code, far future) is never kept or sent back',async(p,be)=>{
  be.nowOverride='<img src=x onerror=window.__pwn=1>';await sync(p);be.nowOverride='2099-01-01T00:00:00.000Z';await sync(p);be.nowOverride=null;
  assert.equal(await p.evaluate(()=>window.__pwn),undefined);const cur=await p.evaluate(()=>localStorage.getItem('vc_qs_cur')||'');assert.ok(!/img|2099/.test(cur),cur);
  be.calls.length=0;await sync(p);assert.ok(!/img|2099/.test(lastRA(be).since));});
with_('security: the safety-net note is shown as text',async(p,be)=>{
  await p.evaluate(()=>{localStorage.setItem('vc_qs_off',JSON.stringify({at:'<img src=x onerror=window.__pwn=2>',n:'<b>9</b>'}));showPage('more',document.getElementById('bnav-more'));});
  await p.waitForTimeout(300);assert.equal(await p.evaluate(()=>window.__pwn),undefined);assert.equal(await p.locator('#sync-info-rows b').count(),0);});
with_('security: requests still carry the sign-in token',async(p,be)=>{await p.evaluate(()=>vcPayPull(true));
  const urls=be.log.filter(l=>l.action==='changes').map(l=>l.url);assert.ok(urls.length&&urls.every(u=>/[?&]t=tok123/.test(u)));});

(async()=>{let pass=0,fail=0;const only=process.env.ONLY?new RegExp(process.env.ONLY):null;
  for(const t of tests){if(only&&!only.test(t.n))continue;try{await t.f();pass++;console.log('PASS',t.n);}catch(e){fail++;console.log('FAIL',t.n,'\n   ',(process.env.FULL?String(e.message):String(e.message).split('\n')[0]));}}
  console.log(`\n${pass} passed, ${fail} failed`);process.exit(fail?1:0);})();
