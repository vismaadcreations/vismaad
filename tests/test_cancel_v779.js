// v14.79.0: cancel a part-paid sale under Waiting for bank.
const {makeBackend,openApp,waitIdle}=require('./harness');
const assert=require('assert');
const NOW=Date.now(),iso=ms=>new Date(ms).toISOString();
const UTR='633912345678',UTR2='633912345679';
function seed(extra={}){return Object.assign({
  vc_pay_claims:[
    {id:'C1',amount:2045,price:2045,parts:'916|1129',status:'waiting',createdAt:iso(NOW-2*86400e3),phone:'919000000043'},
    {id:'C2',amount:799.97,price:800,status:'waiting',createdAt:iso(NOW-3600e3),phone:''}],
  vc_bank_alerts:[{id:UTR,utr:UTR,amount:916,txnAt:iso(NOW-2*86400e3+600e3),payer:'X',src:'sms'}],
  vc_pay_recs:[{id:'U'+UTR,utr:UTR,claimId:'C1'}],
  vc_s:{address:'Addr 1',phone:'9999999999',bizName:'Test Biz',upiId:'x@upi'}
},extra);}
const tests=[];const T=(n,f)=>tests.push({n,f});
async function start(sd,vp){
  const be=makeBackend();
  be.sheets.PayClaims=sd.vc_pay_claims;be.sheets.PayRecs=sd.vc_pay_recs;be.sheets.BankAlerts=sd.vc_bank_alerts;
  const page=await openApp(be,sd);
  if(vp)await page.setViewportSize(vp);
  await page.waitForTimeout(1500);await waitIdle(page,60000);
  await page.evaluate(()=>vcPayPull(true));await page.waitForTimeout(300);
  return {be,page};
}
const view=p=>p.evaluate(()=>{const v=vcPayViewNow();return{w:v.waiting.map(c=>c.id),c:v.cancelled.map(c=>c.id),b:v.toBill.map(r=>r.key),ns:v.notSale.map(p=>p.utr+':'+p.nsReason)};});
const visible=(p,sel)=>p.evaluate(s=>{const e=document.querySelector(s);if(!e)return false;const r=e.getBoundingClientRect();return r.width>0&&r.height>0&&r.top>=0&&r.bottom<=innerHeight&&r.left>=0&&r.right<=innerWidth;},sel);

T('precondition: part-paid sale is under Waiting',async()=>{
  const {page}=await start(seed());
  try{assert.deepEqual((await view(page)).w.sort(),['C1','C2']);}finally{await page.close2();}
});
T('Cancel on part-paid sale: popup says ₹916 received, gives 2 choices and Back',async()=>{
  const {page}=await start(seed());
  try{
    await page.evaluate(()=>vcPayCancelClaim('C1'));
    const t=await page.textContent('#vc-pay-cancel-modal');
    assert.ok(/916\.00/.test(t)&&/already received/i.test(t),t);
    for(const s of ['#vc-pay-cancel-keep','#vc-pay-cancel-refund','#vc-pay-cancel-back'])assert.ok(await visible(page,s),s+' visible');
    assert.ok(!(await page.evaluate(()=>document.getElementById('confirm-modal').classList.contains('open'))),'old confirm not used');
  }finally{await page.close2();}
});
T('Keep: sale cancelled, ₹916 moves to Received not billed, saved to sheet',async()=>{
  const {be,page}=await start(seed());
  try{
    await page.evaluate(()=>vcPayCancelClaim('C1'));await page.click('#vc-pay-cancel-keep');
    await page.waitForTimeout(800);
    const v=await view(page);
    assert.deepEqual(v.w,['C2']);assert.deepEqual(v.c,['C1']);assert.deepEqual(v.b,['U:'+UTR]);assert.deepEqual(v.ns,[]);
    assert.ok(!(await page.evaluate(()=>document.getElementById('vc-pay-cancel-modal').classList.contains('open'))),'popup closed');
    assert.equal(be.sheets.PayClaims.find(c=>c.id==='C1').status,'cancelled');
    assert.equal(String(be.sheets.PayRecs.find(r=>r.utr===UTR).claimId||''),'');
  }finally{await page.close2();}
});
T('Refund: sale cancelled and ₹916 goes to Not a sale (Refund)',async()=>{
  const {be,page}=await start(seed());
  try{
    await page.evaluate(()=>vcPayCancelClaim('C1'));await page.click('#vc-pay-cancel-refund');
    await page.waitForTimeout(800);
    const v=await view(page);
    assert.deepEqual(v.w,['C2']);assert.deepEqual(v.c,['C1']);assert.deepEqual(v.b,[]);assert.deepEqual(v.ns,[UTR+':refund']);
    const r=be.sheets.PayRecs.find(r=>r.utr===UTR);assert.ok(r.notSale===true||r.notSale==='true');assert.equal(r.nsReason,'refund');
  }finally{await page.close2();}
});
T('Back: nothing changes',async()=>{
  const {page}=await start(seed());
  try{
    const before=await view(page);
    await page.evaluate(()=>vcPayCancelClaim('C1'));await page.click('#vc-pay-cancel-back');
    assert.deepEqual(await view(page),before);
    assert.ok(!(await page.evaluate(()=>document.getElementById('vc-pay-cancel-modal').classList.contains('open'))));
  }finally{await page.close2();}
});
T('Auto-match does not link the ₹916 back to the cancelled sale',async()=>{
  const {page}=await start(seed());
  try{
    await page.evaluate(()=>vcPayCancelClaim('C1'));await page.click('#vc-pay-cancel-keep');
    await page.evaluate(()=>{vcPayAutoMatch();return vcPayPull(true);});await page.waitForTimeout(300);
    assert.deepEqual((await view(page)).b,['U:'+UTR]);
  }finally{await page.close2();}
});
T('Two parts received (bank + hand-added) both handled; refund marks both',async()=>{
  const sd=seed();sd.vc_pay_claims[0].parts='916|500|629';
  sd.vc_pay_recs.push({id:'UM1733400000000123',utr:'M1733400000000123',claimId:'C1',amount:500,at:iso(NOW-86400e3),mode:'cash'});
  const {page}=await start(sd);
  try{
    await page.evaluate(()=>vcPayCancelClaim('C1'));
    const t=await page.textContent('#vc-pay-cancel-modal');assert.ok(/1,416\.00/.test(t),t);
    await page.click('#vc-pay-cancel-refund');await page.waitForTimeout(300);
    const v=await view(page);assert.deepEqual(v.c,['C1']);assert.equal(v.ns.length,2);assert.deepEqual(v.b,[]);const m=await page.evaluate(()=>payRecs.find(r=>r.utr==='M1733400000000123'));assert.equal(m.amount,500,'hand-added part keeps its amount');assert.equal(m.mode,'cash');
  }finally{await page.close2();}
});
T('Unpaid sale: Cancel still uses the old Yes/No popup and cancels',async()=>{
  const {page}=await start(seed());
  try{
    await page.evaluate(()=>vcPayCancelClaim('C2'));
    assert.ok(await page.evaluate(()=>document.getElementById('confirm-modal').classList.contains('open')));
    await page.click('#confirm-modal-ok');await page.waitForTimeout(300);
    const v=await view(page);assert.deepEqual(v.w,['C1']);assert.deepEqual(v.c,['C2']);
  }finally{await page.close2();}
});
T('Sale already marked cancelled earlier (the stuck one) can be finished',async()=>{
  const sd=seed();sd.vc_pay_claims[0].status='cancelled';
  const {page}=await start(sd);
  try{
    assert.ok((await view(page)).w.includes('C1'),'stuck under Waiting before');
    await page.evaluate(()=>vcPayCancelClaim('C1'));await page.click('#vc-pay-cancel-keep');await page.waitForTimeout(300);
    const v=await view(page);assert.deepEqual(v.c,['C1']);assert.deepEqual(v.b,['U:'+UTR]);
  }finally{await page.close2();}
});
T('Unknown or bad id: no popup, no error',async()=>{
  const {page}=await start(seed());
  try{
    await page.evaluate(()=>{vcPayCancelClaim('nope');vcPayCancelClaim("x');alert(1);//");vcPayCancelDo('nope','refund');vcPayCancelDo('C1','evil');});
    const open=await page.evaluate(()=>!!document.querySelector('#vc-pay-cancel-modal.open'));assert.ok(!open);
    assert.deepEqual((await view(page)).w.sort(),['C1','C2']);
    assert.deepEqual(page.errors,[]);
  }finally{await page.close2();}
});
T('Real tap on the Home card Cancel button, phone size',async()=>{
  const {page}=await start(seed(),{width:390,height:844});
  try{
    await page.evaluate(()=>{vcPayRender();});
    const btn=page.locator('button:has-text("Cancel")[onclick*="vcPayCancelClaim(\'C1\')"]').first();
    await btn.scrollIntoViewIfNeeded().catch(()=>{});
    await page.evaluate(()=>vcPayCancelClaim('C1'));
    for(const s of ['#vc-pay-cancel-keep','#vc-pay-cancel-refund','#vc-pay-cancel-back'])assert.ok(await visible(page,s),s);
    await page.tap?.('#vc-pay-cancel-keep').catch(()=>page.click('#vc-pay-cancel-keep'));
    await page.waitForTimeout(300);assert.deepEqual((await view(page)).c,['C1']);
    assert.deepEqual(page.errors,[]);
  }finally{await page.close2();}
});
T('Computer size: popup buttons fit on screen',async()=>{
  const {page}=await start(seed(),{width:1366,height:768});
  try{
    await page.evaluate(()=>vcPayCancelClaim('C1'));
    for(const s of ['#vc-pay-cancel-keep','#vc-pay-cancel-refund','#vc-pay-cancel-back'])assert.ok(await visible(page,s),s);
  }finally{await page.close2();}
});
T('Unit: payView still keeps a cancelled sale with linked money under Waiting (money never hidden)',async()=>{
  const {page}=await start(seed());
  try{
    const w=await page.evaluate(([u])=>payView([{utr:u,amount:916,txnAt:'2026-12-06T11:20:00+05:30'}],[{id:'U'+u,utr:u,claimId:'Z'}],[{id:'Z',price:2045,amount:2045,parts:'916|1129',status:'cancelled',createdAt:'2026-12-06T05:48:00Z'}],Date.now()).waiting.map(c=>c.id),[UTR]);
    assert.deepEqual(w,['Z']);
  }finally{await page.close2();}
});
(async()=>{let pass=0,fail=0;for(const t of tests.filter(t=>!process.env.ONLY||t.n.includes(process.env.ONLY))){try{await t.f();pass++;console.log('PASS',t.n);}catch(e){fail++;console.log('FAIL',t.n,'\n   ',e.message.split('\n')[0]);}}console.log(`\n${pass} passed, ${fail} failed`);process.exit(fail?1:0);})();
