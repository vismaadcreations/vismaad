// v14.78.0 sync fix tests — integration (real app in headless Chromium, fake Apps Script) + unit (functions in page).
const {makeBackend,openApp,waitIdle,writes,writtenIds}=require('./harness');
const assert=require('assert');
const NOW=Date.now();
const inv=(n,extra={})=>({id:'inv'+n,invNo:'INV/2026-27/'+String(n).padStart(3,'0'),invDate:'2026-12-05',custName:'Cust '+n,total:1000,items:[],itemsArr:[],invUpdatedAt:new Date(NOW-3600e3).toISOString(),...extra});
const seed3={vc_inv:[inv(1),inv(2),inv(3)],vc_last_sync_time:NOW-86400e3};
const tests=[];const T=(name,fn)=>tests.push({name,fn});

async function start(be,seed,hooks){
  const page=await openApp(be,seed,hooks||{});
  await page.waitForTimeout(1500);
  await waitIdle(page,60000);
  return page;
}
async function sync(page){await page.evaluate(()=>syncAll(true));await waitIdle(page,60000);}
const label=p=>p.textContent('#sync-label');
const pending=p=>p.evaluate(()=>JSON.parse(localStorage.getItem('vc_sync_pending')||'[]'));

// ── INTEGRATION ──
T('clean sync: Synced, clock advanced, nothing pending',async()=>{
  const be=makeBackend();const page=await start(be,seed3);
  try{
    assert.equal(await label(page),'Synced');
    assert.deepEqual(await pending(page),[]);
    const last=await page.evaluate(()=>JSON.parse(localStorage.getItem('vc_last_sync_time')));
    assert.ok(last>NOW-60e3,'clock advanced');
    assert.deepEqual(['inv1','inv2','inv3'].filter(i=>be.sheets.Invoices.some(r=>r.id===i)),['inv1','inv2','inv3']);
  }finally{await page.close2();}
});
T('one rejected record: Partial, only that record pending, others not resent',async()=>{
  const be=makeBackend({failIds:new Set(['inv2'])});const page=await start(be,seed3);
  try{
    assert.equal(await label(page),'Partial sync');
    assert.deepEqual((await pending(page)).map(x=>x.k),['inv2']);
    assert.ok(be.sheets.Invoices.some(r=>r.id==='inv1')&&be.sheets.Invoices.some(r=>r.id==='inv3'),'good records saved despite bad neighbour');
    be.log.length=0;
    await sync(page);
    const ids=writtenIds(be).filter(i=>/^inv/.test(i));
    assert.ok(ids.includes('inv2'),'failed record retried');
    assert.ok(!ids.includes('inv1')&&!ids.includes('inv3'),'confirmed records NOT resent: '+ids);
    // sheet accepts it now
    be.opts.failIds=new Set();be.log.length=0;
    await sync(page);
    assert.equal(await label(page),'Synced');
    assert.deepEqual(await pending(page),[]);
    assert.equal(await page.evaluate(()=>localStorage.getItem('vc_last_sync_error')),'null');
  }finally{await page.close2();}
});
T('record too long for a web address goes by POST and is saved',async()=>{
  const big=inv(9,{custName:'ਸਿਮਰਨਜੀਤ '.repeat(350)}); // ~3,150 chars, ~25,000 once encoded
  const be=makeBackend({maxUrl:12000,postOk:true});const page=await start(be,{vc_inv:[inv(1),big],vc_last_sync_time:NOW-86400e3});
  try{
    assert.equal(await label(page),'Synced');
    const posts=be.log.filter(l=>l.method==='POST');
    assert.ok(posts.some(l=>l.ids.includes('inv9')),'inv9 sent by POST');
    assert.ok(posts.every(l=>l.hasToken),'POST carries sign-in token');
    assert.ok(!posts.some(l=>l.ids.includes('inv1')),'small record still uses the normal route');
    assert.ok(be.sheets.Invoices.some(r=>r.id==='inv9'));
    assert.ok(!be.log.some(l=>l.status===414),'no over-long address was sent');
  }finally{await page.close2();}
});
T('POST unavailable: big record falls back to the old route, stays pending, no crash',async()=>{
  const big=inv(9,{custName:'ਸਿਮਰਨਜੀਤ '.repeat(350)});
  const be=makeBackend({maxUrl:12000,postOk:false});const page=await start(be,{vc_inv:[inv(1),big],vc_last_sync_time:NOW-86400e3});
  try{
    assert.equal(await label(page),'Partial sync');
    assert.deepEqual((await pending(page)).map(x=>x.k),['inv9']);
    assert.deepEqual(page.errors,[]);
  }finally{await page.close2();}
});
T('sheet never answers: sync stops by itself at the time limit, Sync Now works again',async()=>{
  const be=makeBackend({hangWrites:true});
  const page=await start(be,{vc_inv:[inv(1)],vc_last_sync_time:NOW-86400e3},{VC_SYNC_MAX_MS:4000});
  try{
    // the first sync may already have ended at the limit; run one more and time it
    const t0=Date.now();await sync(page);const took=Date.now()-t0;
    assert.ok(took<12000,'ended in '+took+'ms');
    assert.equal(await label(page),'Partial sync');
    assert.ok((await pending(page)).some(x=>x.k==='inv1'));
    const err=await page.evaluate(()=>JSON.parse(localStorage.getItem('vc_last_sync_error')));
    assert.ok(/too long/i.test(err.msg),'error explains: '+err.msg);
    be.opts.hangWrites=false;be.log.length=0;await sync(page);
    assert.equal(await label(page),'Synced');
  }finally{await page.close2();}
});
T('quick switch to another app does NOT stop the sync',async()=>{
  const be=makeBackend();
  const page=await start(be,{vc_inv:[inv(1)],vc_last_sync_time:NOW-86400e3},{VC_SYNC_MAX_MS:600000});
  try{
    await page.evaluate(()=>{invoices[0].invUpdatedAt=new Date().toISOString();save();if(_autoSyncTimer){clearTimeout(_autoSyncTimer);_autoSyncTimer=null;}});
    be.opts.delayMs=8000;be.log.length=0;
    const p=page.evaluate(()=>syncAll(true));
    await page.waitForFunction(()=>syncing===true);await page.waitForTimeout(800);
    await page.evaluate(()=>{Object.defineProperty(document,'visibilityState',{configurable:true,get:()=>'hidden'});document.dispatchEvent(new Event('visibilitychange'));});
    await page.waitForTimeout(6000);
    await page.evaluate(()=>{Object.defineProperty(document,'visibilityState',{configurable:true,get:()=>'visible'});document.dispatchEvent(new Event('visibilitychange'));});
    await p;await waitIdle(page,30000);
    assert.equal(await label(page),'Synced');
    assert.deepEqual(await pending(page),[]);
    assert.equal(be.log.filter(l=>l.action==='readAll').length,1,'not stopped and restarted');
  }finally{await page.close2();}
});
T('Sync Now on a stuck sync restarts it (no more silent taps)',async()=>{
  const be=makeBackend();
  const page=await start(be,{vc_inv:[inv(1)],vc_last_sync_time:NOW-86400e3},{VC_SYNC_MAX_MS:600000});
  try{
    await page.evaluate(()=>{invoices[0].invUpdatedAt=new Date().toISOString();save();if(_autoSyncTimer){clearTimeout(_autoSyncTimer);_autoSyncTimer=null;}});be.opts.hangWrites=true;
    page.evaluate(()=>syncAll(true));
    await page.waitForFunction(()=>syncing===true);await page.waitForTimeout(1000);
    await page.evaluate(()=>{_syncRun.startedAt=Date.now()-3600e3;});
    be.opts.hangWrites=false;const before=be.log.filter(l=>l.action==='readAll').length;
    await page.evaluate(()=>syncAll(true));await waitIdle(page,30000);
    assert.ok(be.log.filter(l=>l.action==='readAll').length>before,'restarted');
    assert.equal(await label(page),'Synced');
  }finally{await page.close2();}
});
T('progress shows "Syncing… n/total" while uploading',async()=>{
  const be=makeBackend({failIds:new Set(['inv1','inv2','inv3'])}); // first sync leaves all 3 pending
  const page=await start(be,seed3);
  try{
    be.opts.failIds=new Set();be.opts.delayMs=700;
    const seen=[];const poll=setInterval(async()=>{try{seen.push(await label(page));}catch{}},150);
    await sync(page);clearInterval(poll);
    assert.ok(seen.some(s=>/^Syncing… \d+\/3$/.test(s)),'saw progress: '+[...new Set(seen)].join(' | '));
  }finally{await page.close2();}
});
T('Sync card lists records still waiting, safely escaped',async()=>{
  const evil=inv(7,{invNo:'<img src=x onerror="window.__xss=1">'});
  const be=makeBackend({failIds:new Set(['inv2','inv7'])});const page=await start(be,{vc_inv:[inv(1),inv(2),evil],vc_last_sync_time:NOW-86400e3});
  try{
    await page.evaluate(()=>renderSyncInfo());
    const txt=await page.textContent('#sync-info-rows');
    assert.ok(/Waiting to upload \(2\)/.test(txt),txt);
    assert.ok(txt.includes('INV/2026-27/002'));
    assert.ok(txt.includes('<img src=x'),'shown as text');
    // (the Home "orders" list has its own, older unescaped spot — reported separately; this checks the Sync card only)
    assert.equal(await page.evaluate(()=>document.querySelectorAll('#sync-info-rows img').length),0,'no HTML injected into the Sync card');
    be.opts.failIds=new Set();await sync(page);await page.evaluate(()=>renderSyncInfo());
    assert.ok(!/Waiting to upload/.test(await page.textContent('#sync-info-rows')));
  }finally{await page.close2();}
});
T('broken saved retry list never breaks sync',async()=>{
  for(const bad of ['"garbage"','{"a":1}','[1,null,{"s":5},{"s":"Invoices"}]','not json']){
    const be=makeBackend();const page=await openApp(be,{vc_inv:[inv(1)],vc_last_sync_time:NOW-86400e3});
    try{
      await page.evaluate(b=>localStorage.setItem('vc_sync_pending',b),bad);
      await page.waitForTimeout(1200);await waitIdle(page);await sync(page);
      assert.equal(await label(page),'Synced','for '+bad);
      assert.deepEqual(page.errors,[],'for '+bad);
    }finally{await page.close2();}
  }
});
T('tracking and settings changes that fail are retried too',async()=>{
  const trk={'ee123456789in':{status:'Booked',updatedAt:new Date(NOW-3600e3).toISOString()}};
  const be=makeBackend({failIds:new Set(['EE123456789IN','settings'])});
  const page=await start(be,{vc_tracking:trk,vc_s:{address:'Addr 1',phone:'9999999999',updatedAt:new Date(NOW-3600e3).toISOString()},vc_last_sync_time:NOW-86400e3});
  try{
    const ks=(await pending(page)).map(x=>x.k).sort();
    assert.deepEqual(ks,['EE123456789IN','settings']);
    be.opts.failIds=new Set();be.log.length=0;await sync(page);
    const ids=writtenIds(be);
    assert.ok(ids.includes('EE123456789IN')&&ids.includes('settings'),ids.join());
    assert.deepEqual(await pending(page),[]);
  }finally{await page.close2();}
});
T('stock-count "sync first" still refuses on a partial sync, accepts a clean one',async()=>{
  const be=makeBackend({failIds:new Set(['inv2'])});const page=await start(be,seed3);
  try{
    assert.equal(await page.evaluate(()=>scSyncFirst()),false);
    be.opts.failIds=new Set();
    assert.equal(await page.evaluate(()=>scSyncFirst()),true);
  }finally{await page.close2();}
});

T('sheet cannot be read: stops at the limit as "Sync failed", nothing lost',async()=>{
  const be=makeBackend();const page=await start(be,seed3,{VC_SYNC_MAX_MS:4000});
  try{
    await page.evaluate(()=>{invoices[0].invUpdatedAt=new Date().toISOString();save();if(_autoSyncTimer){clearTimeout(_autoSyncTimer);_autoSyncTimer=null;}});
    const clock=await page.evaluate(()=>localStorage.getItem('vc_last_sync_time'));
    be.opts.hangReads=true;
    const t0=Date.now();await sync(page);
    assert.ok(Date.now()-t0<12000);
    assert.equal(await label(page),'Sync failed');
    assert.equal(await page.evaluate(()=>localStorage.getItem('vc_last_sync_time')),clock,'clock not moved');
    be.opts.hangReads=false;be.log.length=0;await sync(page);
    assert.ok(writtenIds(be).includes('inv1'),'the edit is still sent afterwards');
    assert.equal(await label(page),'Synced');
  }finally{await page.close2();}
});
T('smoke: every main page opens on phone and laptop sizes with no errors',async()=>{
  for(const vp of [{width:390,height:844},{width:1366,height:768}]){
    const be=makeBackend();const page=await start(be,seed3);
    try{
      await page.setViewportSize(vp);
      for(const t of ['dash','invoice','inventory','sales','more']){await page.evaluate(x=>showPage(x,document.getElementById('bnav-'+x)),t);await page.waitForTimeout(200);}
      await page.evaluate(()=>renderSyncInfo());
      assert.deepEqual(page.errors,[]);
    }finally{await page.close2();}
  }
});

T('bills the sheet already has (same or newer) are not uploaded again',async()=>{
  const ts=new Date(NOW-3600e3).toISOString(),older=new Date(NOW-7200e3).toISOString();
  const be=makeBackend();
  be.sheets.Invoices=[{...inv(1),invUpdatedAt:ts},{...inv(2),invUpdatedAt:older},{...inv(3),invUpdatedAt:ts}];
  be.sheets.Inventory=[{prodNo:5,name:'Suit',qty:1,updatedAt:ts}];
  const page=await start(be,{vc_inv:[inv(1),inv(2),inv(3)],vc_stk:[{prodNo:5,name:'Suit',qty:1,qtyOriginal:1,updatedAt:ts}],vc_last_sync_time:NOW-86400e3,
    vc_sync_pending:[{s:'Invoices',k:'inv3',l:'Bill 3'}]});
  try{
    const ids=writtenIds(be);
    assert.deepEqual(ids.filter(i=>/^inv/.test(i)),['inv2'],'only the bill the sheet is behind on: '+ids);
    assert.ok(!ids.includes('5'),'product the sheet has is skipped');
    assert.equal(await label(page),'Synced');
    assert.deepEqual(await pending(page),[]);
  }finally{await page.close2();}
});
T('sheet time that cannot be read: record is sent (safe side)',async()=>{
  const be=makeBackend();
  be.sheets.Invoices=[{...inv(1),invUpdatedAt:'not a date'}];
  const page=await start(be,{vc_inv:[inv(1)],vc_last_sync_time:NOW-86400e3});
  try{assert.ok(writtenIds(be).includes('inv1'));}finally{await page.close2();}
});
T('"Last full sync" only shows a sync that fully finished',async()=>{
  const be=makeBackend({failIds:new Set(['inv2'])});
  const page=await start(be,{...seed3,vc_last_full_sync:NOW-5*86400e3});
  try{
    await page.evaluate(()=>renderSyncInfo());
    let t=await page.evaluate(()=>[...document.querySelectorAll('#sync-info-rows .settings-row')].map(r=>r.textContent).find(x=>/Last full sync/.test(x))||'');
    const old=await page.evaluate(n=>_fmtDT(n),NOW-5*86400e3);
    assert.ok(t.includes(old),'partial sync does not move it: '+t);
    // no full sync recorded yet (the iPhone's case): the partial sync time must not be shown as "full"
    await page.evaluate(()=>{localStorage.removeItem('vc_last_full_sync');renderSyncInfo();});
    const partialT=await page.evaluate(()=>_fmtDT(JSON.parse(localStorage.getItem('vc_last_sync_time'))));
    t=await page.evaluate(()=>[...document.querySelectorAll('#sync-info-rows .settings-row')].map(r=>r.textContent).find(x=>/Last full sync/.test(x))||'');
    assert.ok(!t.includes(partialT),'partial time not shown as full: '+t);
    be.opts.failIds=new Set();await sync(page);await page.evaluate(()=>renderSyncInfo());
    t=await page.evaluate(()=>[...document.querySelectorAll('#sync-info-rows .settings-row')].map(r=>r.textContent).find(x=>/Last full sync/.test(x))||'');
    assert.ok(!t.includes(old)&&/\d/.test(t),'moves after a full sync: '+t);
  }finally{await page.close2();}
});

// ── UNIT ──
T('unit: batches are sized by the real (encoded) address length',async()=>{
  const be=makeBackend();const page=await start(be,{});
  try{
    const r=await page.evaluate(()=>{
      const recs=[];for(let i=0;i<30;i++)recs.push({id:'x'+i,name:'ਸ'.repeat(200)});
      const ch=_packBatchChunks(recs);
      return{n:ch.length,max:Math.max(...ch.map(c=>encodeURIComponent('['+c.map(x=>x.js).join(',')+']').length)),lim:GS_URL_DATA_MAX,count:ch.reduce((a,c)=>a+c.length,0)};
    });
    assert.equal(r.count,30,'nothing lost');
    assert.ok(r.max<=r.lim,'every batch under the limit: '+r.max+' > '+r.lim);
    const one=await page.evaluate(()=>_packBatchChunks([{id:'big',n:'ਸ'.repeat(3000)},{id:'s'}]).map(c=>c.map(x=>x.rec.id)));
    assert.deepEqual(one,[['big'],['s']],'oversized record travels alone');
    assert.equal(await page.evaluate(()=>_packBatchChunks([]).length),0);
  }finally{await page.close2();}
});
T('unit: retry list reader cleans bad entries and duplicates',async()=>{
  const be=makeBackend();const page=await start(be,{});
  try{
    const r=await page.evaluate(()=>{
      localStorage.setItem('vc_sync_pending',JSON.stringify([{s:'Invoices',k:'a'},{s:'Invoices',k:'a'},{s:3,k:'b'},null,'x',{s:'Bills',k:'c',l:'<b>'}]));
      return _syncPendingGet();
    });
    assert.deepEqual(r.map(x=>x.s+':'+x.k),['Invoices:a','Bills:c']);
  }finally{await page.close2();}
});

process.on('unhandledRejection',()=>{});
(async()=>{
  let pass=0,fail=0;const only=process.argv[2];
  for(const t of tests){
    if(only&&!t.name.includes(only))continue;
    const t0=Date.now();
    try{await t.fn();pass++;console.log('PASS',t.name,'('+(Date.now()-t0)+'ms)');}
    catch(e){fail++;console.log('FAIL',t.name,'\n     ',String(e.message).split('\n')[0]);}
  }
  console.log(`\n${pass} passed, ${fail} failed`);process.exit(fail?1:0);
})();
