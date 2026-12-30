// v14.80.0: coupons sync across devices (made / not made, and when).
const {makeBackend,openApp,waitIdle,writes}=require('./harness');
const assert=require('assert');
const NOW=Date.now(),iso=ms=>new Date(ms).toISOString();
const TODAY=(d=>d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0'))(new Date());
const T0=iso(NOW-3*86400e3),T1=iso(NOW-3600e3);
const INV={id:'I1',invNo:'VC/26-27/001',invDate:TODAY,isGST:true,grandTotal:2000,shipping:0,costPrice:1000,custName:'Asha',custPhone:'9876543210',
  dispatchMethod:'post',deliveredManual:true,shippingCost:0,invoiceStatus:'Active',updatedAt:T0,invUpdatedAt:T0};
const CFG={id:'cfg',on:true,start:'2026-01-01',base:0.3,updatedAt:T0};
const ACTIVE={id:'CI1',invId:'I1',invNo:'VC/26-27/001',invDate:TODAY,name:'Asha',phones:'9876543210',grand:2000,amount:50,status:'active',code:'VC-50-ABCD',
  expDate:'',activeAt:T1,by:'wife@x.y',estPost:false,updatedAt:T1};
const OFFERED_STALE={id:'CI1',invId:'I1',invNo:'VC/26-27/001',invDate:TODAY,name:'Asha',phones:'9876543210',grand:2000,amount:50,status:'offered',estPost:true,updatedAt:T0};
const tests=[];const T=(n,f)=>tests.push({n,f});
async function start({local=[],sheet=[],inv=INV,vp}={}){
  const be=makeBackend();
  be.sheets.Invoices=[Object.assign({},inv)];be.sheets.Coupons=sheet.map(x=>Object.assign({},x));
  const page=await openApp(be,{vc_inv:[inv],vc_coupons:local});
  if(vp)await page.setViewportSize(vp);
  await page.waitForTimeout(1500);await waitIdle(page,60000);
  await settle(page);
  return {be,page};
}
async function settle(page){await page.evaluate(async()=>{for(let i=0;i<3;i++){await vcxPush();await new Promise(r=>setTimeout(r,200));}});}
const sheetCpn=be=>(be.sheets.Coupons||[]).find(c=>String(c.id)==='CI1');
const localCpn=page=>page.evaluate(()=>{const c=vcCpnGet('CI1');return c&&{status:c.status,code:c.code||'',updatedAt:c.updatedAt,activeAt:c.activeAt||''};});
const cpnWrites=be=>writes(be).filter(l=>l.sheet==='Coupons'&&(l.ids||[]).includes('CI1'));
const setSheet=(be,rec)=>{const a=be.sheets.Coupons=be.sheets.Coupons||[];const i=a.findIndex(x=>x.id===rec.id);if(i>=0)a[i]=Object.assign({},rec);else a.push(Object.assign({},rec));};

// ── the reported bug ──
T('A device with no copy of a coupon made elsewhere does not knock it back to Waiting',async()=>{
  const {be,page}=await start({local:[CFG],sheet:[CFG,ACTIVE]});
  try{
    await page.evaluate(()=>vcxPull(true));await settle(page);
    const s=sheetCpn(be);assert.equal(s.status,'active');assert.equal(s.code,'VC-50-ABCD');
    const l=await localCpn(page);assert.equal(l.status,'active');assert.equal(l.code,'VC-50-ABCD');assert.equal(l.activeAt,T1);
  }finally{await page.close2();}
});
T('A stale Waiting copy rechecked for postage does not overwrite the coupon made elsewhere',async()=>{
  const {be,page}=await start({local:[CFG,OFFERED_STALE],sheet:[CFG,ACTIVE],inv:Object.assign({},INV,{shippingCost:120})});
  try{
    await page.evaluate(()=>vcxPull(true));await settle(page);
    const s=sheetCpn(be);assert.equal(s.status,'active');assert.equal(s.code,'VC-50-ABCD');
    assert.equal((await localCpn(page)).code,'VC-50-ABCD');
  }finally{await page.close2();}
});
// ── timestamps ──
T('A coupon found by the scan carries the old "automatic" time, not now',async()=>{
  const {be,page}=await start({local:[CFG],sheet:[CFG]});
  try{
    const l=await localCpn(page);assert.equal(l.status,'offered');
    assert.equal(l.updatedAt,await page.evaluate(()=>CPN_SCAN_TS));
    assert.equal(sheetCpn(be).status,'offered','still uploaded when the sheet has none');
  }finally{await page.close2();}
});
T('An automatic recheck moves the time by 1 ms only',async()=>{
  const {page}=await start({local:[CFG],sheet:[CFG]});
  try{
    const r=await page.evaluate(()=>{const c=vcCpnGet('CI1');c.estPost=true;c.updatedAt='2026-12-01T10:00:00.000Z';
      invoices[0].shippingCost=120;vcCpnScan();return vcCpnGet('CI1').updatedAt;});
    assert.equal(r,'2026-12-01T10:00:00.001Z');
  }finally{await page.close2();}
});
T('Create still stamps the real time and is uploaded',async()=>{
  const {be,page}=await start({local:[CFG],sheet:[CFG]});
  try{
    await page.evaluate(()=>vcCpnCreate('CI1'));await settle(page);
    const l=await localCpn(page);assert.equal(l.status,'active');assert.ok(Date.parse(l.updatedAt)>NOW-60000);
    assert.equal(sheetCpn(be).code,l.code);assert.ok(l.activeAt);
  }finally{await page.close2();}
});
// ── upload check ──
T('Upload skips a coupon the sheet has a newer version of, and takes the sheet one',async()=>{
  const {be,page}=await start({local:[CFG,ACTIVE],sheet:[CFG,ACTIVE]});
  try{
    setSheet(be,Object.assign({},ACTIVE,{status:'used',usedInvNo:'VC/26-27/009',updatedAt:iso(NOW-60000)}));
    const n0=cpnWrites(be).length;
    await page.evaluate(t=>{const c=vcCpnGet('CI1');c.status='skipped';c.updatedAt=t;const d=_vcxDirty();d.cpn=['CI1'];lsSet('vc_x_dirty',d);},iso(NOW-120000));
    await page.evaluate(()=>vcxPush());
    assert.equal(cpnWrites(be).length,n0,'not written');
    assert.equal(sheetCpn(be).status,'used');assert.equal((await localCpn(page)).status,'used');
    assert.ok(!(await page.evaluate(()=>(_vcxDirty().cpn||[]).length)),'no longer waiting to upload');
  }finally{await page.close2();}
});
T('Upload sends a change newer than the sheet',async()=>{
  const {be,page}=await start({local:[CFG,ACTIVE],sheet:[CFG,ACTIVE]});
  try{
    await page.evaluate(()=>{vcCpnSet('CI1',{sentAt:new Date().toISOString()});return vcxPush();});
    assert.ok(sheetCpn(be).sentAt,'sent date reached the sheet');
  }finally{await page.close2();}
});
T('Coupons tab cannot be read: nothing is written, the change waits for next time',async()=>{
  const {be,page}=await start({local:[CFG,ACTIVE],sheet:[CFG,ACTIVE]});
  try{
    be.opts.failReadSheets=new Set(['Coupons']);
    const n0=cpnWrites(be).length;
    const ok=await page.evaluate(()=>{vcCpnSet('CI1',{sentAt:new Date().toISOString()});return vcxPush();});
    assert.equal(ok,false);assert.equal(cpnWrites(be).length,n0);
    assert.deepEqual(await page.evaluate(()=>_vcxDirty().cpn),['CI1']);
    be.opts.failReadSheets=null;
    assert.equal(await page.evaluate(()=>vcxPush()),true);assert.ok(sheetCpn(be).sentAt);
  }finally{await page.close2();}
});
// ── download ──
T('A tab that fails to load no longer stops coupons downloading',async()=>{
  const {be,page}=await start({local:[CFG,OFFERED_STALE],sheet:[CFG,OFFERED_STALE]});
  try{
    be.opts.failReadSheets=new Set(['SalesBook','DebitNotes']);
    setSheet(be,ACTIVE);
    const ok=await page.evaluate(()=>vcxPull(true));
    assert.equal(ok,false,'reports the failed tab');
    assert.equal((await localCpn(page)).code,'VC-50-ABCD');
  }finally{await page.close2();}
});
T('Opening the Coupons page fetches the latest coupons',async()=>{
  const {be,page}=await start({local:[CFG,OFFERED_STALE],sheet:[CFG,OFFERED_STALE]});
  try{
    setSheet(be,ACTIVE);
    await page.evaluate(()=>showSubPage('coupons'));
    await page.waitForFunction(()=>/VC-50-ABCD/.test(document.getElementById('vc-cpn-page').textContent),null,{timeout:5000});
  }finally{await page.close2();}
});
T("Don't give on a stale Waiting copy: checks the sheet first and leaves the coupon made elsewhere",async()=>{
  const {be,page}=await start({local:[CFG,OFFERED_STALE],sheet:[CFG,OFFERED_STALE]});
  try{
    setSheet(be,Object.assign({},ACTIVE,{updatedAt:iso(Date.now())}));
    await page.evaluate(()=>vcCpnSkip('CI1'));await page.waitForTimeout(300);await settle(page);
    assert.equal(sheetCpn(be).status,'active');assert.equal((await localCpn(page)).status,'active');
  }finally{await page.close2();}
});
T('Later on a stale Waiting copy: checks the sheet first and leaves the coupon made elsewhere',async()=>{
  const {be,page}=await start({local:[CFG,OFFERED_STALE],sheet:[CFG,OFFERED_STALE]});
  try{
    setSheet(be,Object.assign({},ACTIVE,{updatedAt:iso(Date.now())}));
    await page.evaluate(()=>vcCpnLater('CI1'));await page.waitForTimeout(300);await settle(page);
    const s=sheetCpn(be);assert.equal(s.status,'active');assert.ok(!s.laterAt);
  }finally{await page.close2();}
});
T("Don't give still works when nothing changed elsewhere",async()=>{
  const {be,page}=await start({local:[CFG],sheet:[CFG]});
  try{
    await page.evaluate(()=>vcCpnSkip('CI1'));await page.waitForTimeout(300);await settle(page);
    assert.equal(sheetCpn(be).status,'skipped');assert.ok(sheetCpn(be).skippedAt);
  }finally{await page.close2();}
});
// ── when made ──
for(const vp of [{width:390,height:844},{width:1280,height:800}]){
  T('Coupons list shows "Made on" date, fits the screen at '+vp.width+'px',async()=>{
    const {page}=await start({local:[CFG,ACTIVE],sheet:[CFG,ACTIVE],vp});
    try{
      await page.evaluate(()=>showSubPage('coupons'));await page.waitForTimeout(500);
      const r=await page.evaluate(()=>{const b=document.getElementById('vc-cpn-page');return{t:b.textContent,over:document.documentElement.scrollWidth>innerWidth+1};});
      const d=new Date(Date.parse(T1)+330*6e4).toISOString().slice(0,10).split('-').reverse().join('-'); // the day in India (v15.75.0; was the day in London)
      assert.ok(r.t.includes('Made '+d),r.t.slice(0,400));assert.ok(!r.over,'no sideways scroll');
    }finally{await page.close2();}
  });
}
T('Hostile text in a coupon from the sheet is shown as text, not run',async()=>{
  const bad=Object.assign({},ACTIVE,{name:'<img src=x onerror="window.__x=1">',activeAt:'<b>x</b>',code:'VC-50-ABCD'});
  const {page}=await start({local:[CFG,bad],sheet:[CFG,bad]});
  try{
    await page.evaluate(()=>showSubPage('coupons'));await page.waitForTimeout(500);
    assert.equal(await page.evaluate(()=>window.__x),undefined);
    assert.equal(await page.evaluate(()=>document.querySelectorAll('#vc-cpn-page img').length),0);
  }finally{await page.close2();}
});
T('No page errors during a normal open and sync',async()=>{
  const {page}=await start({local:[CFG,ACTIVE],sheet:[CFG,ACTIVE]});
  try{assert.deepEqual(page.errors,[]);}finally{await page.close2();}
});

(async()=>{
  let pass=0,fail=0;const only=process.argv[2];
  for(const t of tests){
    if(only&&!t.n.includes(only))continue;
    try{await t.f();pass++;console.log('PASS',t.n);}catch(e){fail++;console.log('FAIL',t.n,'\n   ',String(e.message).split('\n')[0]);}
  }
  console.log(`\n${pass} passed, ${fail} failed`);process.exit(fail?1:0);
})();
