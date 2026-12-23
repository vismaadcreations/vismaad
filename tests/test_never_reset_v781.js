// v14.81.0: "Never remind" list cleared; old missed deliveries marked done; Never asks first; resend button.
const {makeBackend,openApp,waitIdle,writes}=require('./harness');
const assert=require('assert');
const BUYER1='9000000041',BUYER2='9000000042',OLDM='9000000002',OTHER='9000000001';
const TS='2026-06-01T00:00:00.000Z';
const mk=(o)=>Object.assign({isGST:true,grandTotal:1745,shipping:0,custState:'Punjab',dispatchMethod:'post',invoiceStatus:'Active',
  itemsArr:[{desc:'Suit',qty:1,rate:1745}],invUpdatedAt:TS,updatedAt:TS,dispatchDate:'2026-11-20'},o);
const INVS=[
  mk({id:'A1',invNo:'INV/2026-27/059',invDate:'2026-12-05',custName:'Buyer one',custPhone:BUYER1,tracking:'CP900000040IN'}),
  mk({id:'B1',invNo:'INV/2026-27/031',invDate:'2026-11-19',custName:'Buyer Two',custPhone:BUYER2,tracking:'CP900000022IN'}),
  mk({id:'C1',invNo:'INV-133',invDate:'2026-05-02',custName:'Old Manual',custPhone:OLDM,deliveredManual:true,deliveredManualOn:'2026-05-10'}),
  mk({id:'D1',invNo:'INV/2026-27/040',invDate:'2026-11-22',custName:'Other Person',custPhone:OTHER,tracking:'CP900000019IN'}),
  mk({id:'E1',invNo:'INV/2026-27/052',invDate:'2026-11-30',custName:'Two Parcels',custPhone:'9000000003',tracking:'CP900000053IN,CP900000036IN'}),
  mk({id:'F1',invNo:'INV/2026-27/070',invDate:'2026-12-08',custName:'Not Yet',custPhone:'9000000004',tracking:'CP999999999IN'}),
];
const tdr=(id,st,on)=>({id,status:st,deliveredOn:on,updatedAt:TS,source:'import'});
const TRK=[tdr('CP900000040IN','Delivered','2026-12-09'),tdr('CP900000022IN','Delivered','2026-11-26'),tdr('CP900000019IN','Delivered','2026-11-30'),
  tdr('CP900000053IN','Delivered','2026-12-08'),tdr('CP900000036IN','Delivered','2026-12-08'),tdr('CP999999999IN','In Transit','')];
const NEVER=[BUYER1,BUYER2,OLDM].map(p=>({id:p+'_review_never_2026',phone:p,type:'review_never',year:'2026',sentDate:'2026-06-01',name:''}));
const SENT_E=['CP900000053IN','CP900000036IN'].map(t=>({id:'9000000003_delivery_review_'+t+'_2026',phone:'9000000003',type:'delivery_review_'+t,year:'2026',sentDate:'2026-12-08',name:'',updatedAt:'2026-12-08T09:53:28.903Z'}));
const tests=[];const T=(n,f)=>tests.push({n,f});
async function start({vp,extraMsg=[],seed={},be:be0}={}){
  const be=be0||makeBackend();
  if(!be0){
    be.sheets.Invoices=INVS.map(x=>Object.assign({},x));
    be.sheets.Tracking=TRK.map(x=>Object.assign({},x));
    be.sheets.MessageLog=[...NEVER,...SENT_E,...extraMsg].map(x=>Object.assign({},x));
  }
  const trk={};TRK.forEach(t=>trk[t.id]=Object.assign({},t));
  const page=await openApp(be,Object.assign({vc_inv:INVS,vc_tracking:trk,vc_review_never:{[BUYER2]:true}},seed),{});
  await page.addInitScript(()=>{window.__opened=[];window.open=(u)=>{window.__opened.push(String(u));return null;};});
  await page.evaluate(()=>{window.__opened=[];window.open=(u)=>{window.__opened.push(String(u));return null;};});
  if(vp)await page.setViewportSize(vp);
  await page.waitForTimeout(1500);await waitIdle(page,60000);
  await page.waitForFunction(()=>_sessionSheetRead===true,null,{timeout:30000});
  await page.waitForTimeout(1200);
  return {be,page};
}
const msgRows=(be,type)=>(be.sheets.MessageLog||[]).filter(r=>r.type===type);
async function flush(page){await page.evaluate(async()=>{await syncAll(true);});await waitIdle(page,60000);}

// ── clearing the Never list ──
T('Every customer on the old Never list is cleared (sheet rows and this device\'s own list)',async()=>{
  const {page}=await start();
  try{
    const r=await page.evaluate(p=>p.map(x=>isReviewNever(x)),[BUYER1,BUYER2,OLDM]);
    assert.deepEqual(r,[false,false,false]);
  }finally{await page.close2();}
});
T('Only Buyer One\'s parcel (delivered on/after 09-Dec) is waiting; old missed ones are marked done',async()=>{
  const {page}=await start();
  try{
    const keys=await page.evaluate(()=>getPendingDeliveryReviews('all',true).map(x=>x.trackNo).sort());
    assert.ok(keys.includes('CP900000040IN'),'Buyer One pending');
    assert.ok(!keys.includes('CP900000022IN'),'BuyerTwo done');
    assert.ok(!keys.some(k=>k==='MANUAL_C1'),'old manual done');
  }finally{await page.close2();}
});
T('A customer who was never on the Never list is not touched (still waiting if not sent)',async()=>{
  const {page}=await start();
  try{
    const keys=await page.evaluate(()=>getPendingDeliveryReviews('all',true).map(x=>x.trackNo));
    assert.ok(keys.includes('CP900000019IN'));
  }finally{await page.close2();}
});
T('The old missed ones are recorded as done on the sheet, so the other phone agrees',async()=>{
  const {be,page}=await start();
  try{
    await flush(page);
    assert.equal(msgRows(be,'delivery_review_CP900000022IN').length,1,'BuyerTwo uploaded');
    assert.equal(msgRows(be,'delivery_review_MANUAL_C1').length,1,'old manual uploaded');
    assert.equal(msgRows(be,'delivery_review_CP900000040IN').length,0,'Buyer One NOT marked');
  }finally{await page.close2();}
});
T('The popup comes up for Buyer One and nobody from the old list',async()=>{
  const {page}=await start();
  try{
    await page.evaluate(()=>checkReviewPopup());await page.waitForTimeout(300);
    const r=await page.evaluate(()=>({open:document.getElementById('review-popup').classList.contains('open'),
      q:_reviewPopupQueue.map(e=>e.trackNo)}));
    assert.ok(r.open);assert.ok(r.q.includes('CP900000040IN'));
    assert.ok(!r.q.includes('CP900000022IN'));assert.ok(!r.q.includes('MANUAL_C1'));
  }finally{await page.close2();}
});
T('The clearing runs once per device: a second start does not mark anything again',async()=>{
  const {be,page}=await start();
  try{
    await flush(page);
    const n=await page.evaluate(()=>{const a=msgLog.length;vcNeverResetOnce();return msgLog.length-a;});
    assert.equal(n,0);
    assert.equal(await page.evaluate(()=>lsGet('vc_never_reset_v1',null)),'1');
  }finally{await page.close2();}
});
T('A Never chosen after the clearing (on another device) is still respected',async()=>{
  const {page}=await start({extraMsg:[{id:BUYER1+'_review_never_2026b',phone:BUYER1,type:'review_never',year:'2026',sentDate:'2026-12-10',name:'',updatedAt:'2026-12-10T05:00:00.000Z'}]});
  try{
    assert.equal(await page.evaluate(p=>isReviewNever(p),BUYER1),true);
  }finally{await page.close2();}
});
T('Unit: a Never row with no time, a bad time, or a time before the clearing counts as cleared',async()=>{
  const {page}=await start();
  try{
    const r=await page.evaluate(()=>[_neverEntryLive({}),_neverEntryLive({updatedAt:'junk'}),_neverEntryLive({updatedAt:'2026-06-01T00:00:00Z'}),
      _neverEntryLive({updatedAt:'Thu Dec 10 2026 10:00:00 GMT+0530 (India Standard Time)'}),_neverEntryLive({updatedAt:null})]);
    assert.deepEqual(r,[false,false,false,true,false]);
  }finally{await page.close2();}
});

// ── Never asks first ──
T('🚫 Never asks "Are you sure?"; Cancel leaves the customer as is',async()=>{
  const {page}=await start();
  try{
    await page.evaluate(p=>askNeverReview(p,'Buyer one','list'),BUYER1);
    assert.ok(await page.evaluate(()=>document.getElementById('confirm-modal').classList.contains('open')));
    await page.click('#confirm-modal-cancel');
    assert.equal(await page.evaluate(p=>isReviewNever(p),BUYER1),false);
  }finally{await page.close2();}
});
T('Confirming Never saves it with a time and sends it to the sheet',async()=>{
  const {be,page}=await start();
  try{
    await page.evaluate(p=>askNeverReview(p,'Buyer one','list'),BUYER1);
    await page.click('#confirm-modal-ok');await page.waitForTimeout(800);
    assert.equal(await page.evaluate(p=>isReviewNever(p),BUYER1),true);
    const rows=msgRows(be,'review_never').filter(r=>String(r.phone)===BUYER1&&r.updatedAt&&Date.parse(r.updatedAt)>Date.parse('2026-12-09T15:00:00Z'));
    assert.ok(rows.length>=1,'new never row on sheet');
  }finally{await page.close2();}
});
T('Never from the popup asks first, sits above the popup, and the popup moves on after OK',async()=>{
  const {page}=await start();
  try{
    await page.evaluate(()=>checkReviewPopup());await page.waitForTimeout(300);
    const btn=page.locator('#review-popup-content button',{hasText:'Never'});
    await btn.click();
    assert.ok(await page.evaluate(()=>document.getElementById('confirm-modal').classList.contains('open')));
    await page.click('#confirm-modal-ok');await page.waitForTimeout(300);
    assert.equal(await page.evaluate(()=>_reviewPopupIdx),1);
  }finally{await page.close2();}
});

// ── resend button ──
T('Delivered sale: "Send delivered message" opens WhatsApp with the message and records it',async()=>{
  const {page}=await start();
  try{
    const r=await page.evaluate(()=>{const inv=invoices.find(i=>i.id==='D1');return vcDeliveredMsgEntries(inv).length;});
    assert.equal(r,1);
    await page.evaluate(()=>vcSendDeliveredMsg('D1'));
    const u=await page.evaluate(()=>window.__opened);
    assert.equal(u.length,1);assert.ok(/^https:\/\/wa\.me\/919000000001\?text=/.test(u[0]),u[0]);
    assert.ok(/Other/.test(decodeURIComponent(u[0])));
    assert.equal(await page.evaluate(()=>hasSentMsg('9000000001','delivery_review_CP900000019IN',new Date().getFullYear())),true);
  }finally{await page.close2();}
});
T('Resend works again even after the message was already recorded as sent',async()=>{
  const {page}=await start();
  try{
    await page.evaluate(()=>vcSendDeliveredMsg('E1','CP900000053IN'));
    const u=await page.evaluate(()=>window.__opened);
    assert.equal(u.length,1);assert.ok(/Package%201%20of%202/.test(u[0]));
  }finally{await page.close2();}
});
T('Two delivered parcels: asks which parcel first',async()=>{
  const {page}=await start();
  try{
    await page.evaluate(()=>vcSendDeliveredMsg('E1'));
    const r=await page.evaluate(()=>({sheet:!!document.getElementById('ui-sheet-bg'),opened:window.__opened.length,txt:(document.getElementById('ui-sheet-bg')||{}).textContent||''}));
    assert.ok(r.sheet);assert.equal(r.opened,0);assert.ok(/Package 1/.test(r.txt)&&/Package 2/.test(r.txt));
  }finally{await page.close2();}
});
T('The ••• menu shows the option only on delivered sales',async()=>{
  const {page}=await start();
  try{
    const has=await page.evaluate(()=>{const out={};['D1','F1'].forEach(id=>{const inv=invoices.find(i=>i.id===id);out[id]=vcDeliveredMsgEntries(inv).length>0;});return out;});
    assert.deepEqual(has,{D1:true,F1:false});
    await page.evaluate(()=>{showPage&&showPage('sales');});await page.waitForTimeout(600);
    const ok=await page.evaluate(()=>{const i=salesFiltered.findIndex(x=>x.id==='D1');if(i<0)return 'not listed';
      const b=document.querySelector('.ui-morebtn[onclick="uiInvMenu('+i+',this)"]');uiInvMenu(i,b);
      return (document.getElementById('ui-sheet-bg')||{}).textContent||'';});
    assert.ok(/Send delivered message/.test(ok),ok);
  }finally{await page.close2();}
});
// ── security: hostile names / numbers ──
T('Security: a nasty customer name cannot run code in the popup, Never confirm or menu',async()=>{
  const evil='X\'");window.__pwned=1;//"><img src=x onerror="window.__pwned=2">';
  const {page}=await start();
  try{
    await page.evaluate(n=>{invoices.find(i=>i.id==='A1').custName=n;},evil);
    await page.evaluate(()=>checkReviewPopup());await page.waitForTimeout(300);
    await page.locator('#review-popup-content button',{hasText:'Never'}).click();
    await page.waitForTimeout(300);
    const body=await page.evaluate(()=>document.getElementById('confirm-modal-body').innerHTML);
    assert.ok(!/<img/i.test(body),body);
    await page.click('#confirm-modal-cancel');
    await page.evaluate(()=>vcSendDeliveredMsg('A1'));
    assert.equal(await page.evaluate(()=>window.__pwned||0),0);
    const u=await page.evaluate(()=>window.__opened[0]);assert.ok(/^https:\/\/wa\.me\/\d+\?text=/.test(u));
  }finally{await page.close2();}
});
T('Security: a nasty tracking number cannot run code in the parcel picker',async()=>{
  const {page}=await start();
  try{
    await page.evaluate(()=>{const bad='<IMG SRC=X ONERROR=WINDOW.__PWNED=3>';trackingData[bad]={status:'Delivered',deliveredOn:'2026-12-08'};
      invoices.find(i=>i.id==='E1').tracking+=','+bad;vcSendDeliveredMsg('E1');});
    await page.waitForTimeout(300);
    assert.equal(await page.evaluate(()=>window.__PWNED||window.__pwned||0),0);
    assert.equal(await page.evaluate(()=>document.querySelectorAll('#ui-sheet-bg img').length),0);
  }finally{await page.close2();}
});
T('Security: unknown bill id or bill with no phone does nothing harmful',async()=>{
  const {page}=await start();
  try{
    await page.evaluate(()=>{vcSendDeliveredMsg('nope');vcSendDeliveredMsg(undefined);const d=invoices.find(i=>i.id==='D1');d.custPhone='';d.custWhatsapp='';vcSendDeliveredMsg('D1');});
    assert.equal(await page.evaluate(()=>window.__opened.length),0);assert.deepEqual(page.errors,[]);
  }finally{await page.close2();}
});

// ── phone and computer sizes ──
for(const [name,vp] of [['phone',{width:390,height:844}],['computer',{width:1366,height:768}]]){
  T('Popup and confirm fit on the '+name+' screen',async()=>{
    const {page}=await start({vp});
    try{
      await page.evaluate(()=>checkReviewPopup());await page.waitForTimeout(300);
      await page.locator('#review-popup-content button',{hasText:'Never'}).click();
      const box=await page.locator('#confirm-modal-ok').boundingBox();
      assert.ok(box&&box.y+box.height<=vp.height&&box.x>=0&&box.x+box.width<=vp.width,JSON.stringify(box));
      assert.deepEqual(page.errors,[]);
    }finally{await page.close2();}
  });
}

(async()=>{let pass=0,fail=0;const only=process.argv[2];
  for(const t of tests){if(only&&!t.n.includes(only))continue;
    try{await t.f();pass++;console.log('PASS',t.n);}catch(e){fail++;console.log('FAIL',t.n,'\n   ',e.message.split('\n')[0]);}}
  console.log(`\n${pass} passed, ${fail} failed`);process.exit(fail?1:0);})();
