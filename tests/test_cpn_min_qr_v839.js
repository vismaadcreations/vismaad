// v15.38.1: Take payment. A coupon that cannot be used because the order is under Rs 1,500 no longer stops the QR.
const {makeBackend,openApp,waitIdle}=require('./harness');
const assert=require('assert');
const NOW=Date.now(),iso=ms=>new Date(ms).toISOString();
const PH='9000000001';
const EXP=iso(NOW+20*86400e3).slice(0,10);
const CPN={id:'K1',code:'VC-50-AAAA',amount:50,status:'active',phones:PH,name:'Test Customer',expDate:EXP,activeAt:iso(NOW-86400e3),updatedAt:iso(NOW-60000)};
const tests=[];const T=(n,f)=>tests.push({n,f});
async function start(cpn,vp){
  const be=makeBackend();be.sheets.Coupons=[Object.assign({},cpn||CPN)];
  const page=await openApp(be,{vc_coupons:[Object.assign({},cpn||CPN)],vc_pay_claims:[],vc_pay_recs:[],vc_bank_alerts:[],
    vc_s:{address:'Addr 1',phone:'9999999999',bizName:'Test Biz',upiId:'x@upi',upiName:'Test'}});
  if(vp)await page.setViewportSize(vp);
  await page.waitForTimeout(1500);await waitIdle(page,60000);
  await page.evaluate(()=>vcPayOpenTake({noClip:true}));
  return {be,page};
}
async function fill(page,price,o={}){
  if(o.phone!=='')await page.fill('#vc-take-phone',o.phone||PH);
  await page.fill('#vc-take-price',String(price));
  if(o.cash)await page.fill('#vc-take-cash',String(o.cash));
  await page.waitForTimeout(600);
}
async function make(page){await page.click('#vc-take-make');
  // done, or a question is open
  await page.waitForFunction(()=>(!_payPicking&&!document.getElementById('vc-take-make').disabled)||document.getElementById('confirm-modal').classList.contains('open'),null,{timeout:20000});await page.waitForTimeout(700);}
const state=p=>p.evaluate(()=>({n:payClaims.length,c:payClaims.length?JSON.parse(JSON.stringify(payClaims[payClaims.length-1])):null,
  cpn:JSON.parse(JSON.stringify(vcCpnGet('K1'))),qr:!!document.querySelector('#vc-take-single canvas,#vc-take-single img,#vc-take-single svg')&&document.getElementById('vc-take-out').offsetHeight>0,
  box:document.getElementById('vc-take-cpn').innerText,ask:document.getElementById('confirm-modal').classList.contains('open')}));
function fullPrice(r,price){
  assert.equal(r.n,1,'one sale made');assert.ok(r.qr,'QR shown');assert.equal(r.c.price,price);
  assert.ok(r.c.amount<=price&&r.c.amount>price-5,'QR amount '+r.c.amount);
  assert.ok(!r.c.cpnId&&!r.c.cpnAmt&&!r.c.cpnCode,'no coupon on the sale');
  assert.equal(r.cpn.status,'active','coupon stays free');assert.ok(!r.cpn.claimId);
}
for(const vp of [{width:390,height:844},{width:1280,height:800}])
T('Order of Rs 1,200, customer has a coupon: QR at full price, coupon kept ('+vp.width+'px)',async()=>{
  const {page}=await start(null,vp);
  try{
    await fill(page,1200);assert.ok(/not applied/.test((await state(page)).box),'note shown before');
    await make(page);const r=await state(page);fullPrice(r,1200);
    assert.ok(/not applied/.test(r.box)&&/1,500/.test(r.box),'note says why: '+r.box);
    const msg=await page.evaluate(()=>vcPayMsgFor(payClaims[0],'PAY'));assert.ok(!/VC-50/.test(msg),'message has no coupon');
    assert.ok(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth+1));
    assert.deepEqual(page.errors,[]);
  }finally{await page.close2();}
});
T('Edge: Rs 1,499.99 gets no coupon, Rs 1,500 gets it',async()=>{
  let {page}=await start();
  try{await fill(page,1499.99);await make(page);fullPrice(await state(page),1499.99);}finally{await page.close2();}
  ({page}=await start());
  try{await fill(page,1500);await make(page);const r=await state(page);
    assert.equal(r.n,1);assert.ok(r.qr);assert.equal(r.c.price,1450);assert.equal(r.c.cpnCode,'VC-50-AAAA');assert.equal(r.cpn.status,'reserved');
  }finally{await page.close2();}
});
T('A code typed by hand on an order under Rs 1,500: QR at full price',async()=>{
  const {page}=await start();
  try{
    await fill(page,1000,{phone:''});
    await page.evaluate(()=>{document.querySelector('#vc-take-cpn details').open=true;});
    await page.fill('#take-cpn-code','VC-50-AAAA');await page.click('#vc-take-cpn details button');await page.waitForTimeout(800);
    await make(page);fullPrice(await state(page),1000);
  }finally{await page.close2();}
});
T('Under Rs 1,500 with part cash: QR for the rest, no coupon',async()=>{
  const {page}=await start();
  try{await fill(page,1200,{cash:500});await make(page);const r=await state(page);
    assert.equal(r.n,1);assert.ok(r.qr);assert.equal(r.c.price,700);assert.equal(r.c.listPrice,1200);assert.ok(!r.c.cpnId);assert.equal(r.cpn.status,'active');
  }finally{await page.close2();}
});
T('Under Rs 1,500 the coupon list is not needed: no question when it cannot be read',async()=>{
  const {be,page}=await start();
  try{be.opts.failReadSheets=new Set(['Coupons']);await fill(page,1200);await make(page);const r=await state(page);
    assert.equal(r.ask,false);fullPrice(r,1200);
  }finally{await page.close2();}
});
T('Price raised after the note, then QR at once: the coupon comes off',async()=>{
  const {page}=await start();
  try{await fill(page,1200);await page.fill('#vc-take-price','2000');await make(page);const r=await state(page);
    assert.equal(r.c.price,1950);assert.equal(r.c.cpnCode,'VC-50-AAAA');
  }finally{await page.close2();}
});
T('Unchanged: Rs 2,000 and the other phone just used the coupon: the QR still stops',async()=>{
  const {be,page}=await start();
  try{await fill(page,2000);
    be.sheets.Coupons=[Object.assign({},CPN,{status:'used',usedInvId:'I1',usedInvNo:'VC/1',updatedAt:iso(Date.now()+1000)})];
    await make(page);const r=await state(page);assert.equal(r.n,0,'no sale at a price the customer was not told');
  }finally{await page.close2();}
});
// The coupon buttons (missing v15.11.0 to v15.38.0)
T("Take payment: Don't use, then QR at full price; Use it brings the coupon back",async()=>{
  const {page}=await start();
  try{
    await fill(page,2000);await page.click('#vc-take-cpn button:has-text("Don\'t use")');
    assert.ok(/This number has a coupon/.test((await state(page)).box));
    await page.click('#vc-take-cpn button:has-text("Use it")');assert.ok(/50 off/.test((await state(page)).box));
    await page.click('#vc-take-cpn button:has-text("Don\'t use")');await make(page);fullPrice(await state(page),2000);
    assert.deepEqual(page.errors,[]);
  }finally{await page.close2();}
});
T("Take payment: Don't use on an order under Rs 1,500, then QR",async()=>{
  const {page}=await start();
  try{await fill(page,1200);await page.click('#vc-take-cpn button:has-text("Don\'t use")');await make(page);fullPrice(await state(page),1200);
    assert.deepEqual(page.errors,[]);}finally{await page.close2();}
});
T('Take payment: a typed code is applied at Rs 2,000; a wrong or script code is refused',async()=>{
  const {page}=await start();
  try{await fill(page,2000,{phone:''});await page.click('#vc-take-cpn summary');
    for(const bad of ['VC-50-ZZZZ','<img src=x>','']){await page.fill('#take-cpn-code',bad);await page.click('#vc-take-cpn details button');
      assert.ok((await page.innerText('#take-cpn-msg')).length>3,'message for '+bad);assert.equal(await page.locator('#vc-take-cpn img').count(),0);}
    await page.fill('#take-cpn-code','vc 50 aaaa');await page.click('#vc-take-cpn details button');
    await make(page);const r=await state(page);assert.equal(r.c.price,1950);assert.equal(r.cpn.status,'reserved');
    assert.deepEqual(page.errors,[]);
  }finally{await page.close2();}
});
T('Take payment: an expired coupon can be reactivated and applied',async()=>{
  const {page}=await start(Object.assign({},CPN,{expDate:'2026-01-01',sentAt:'2025-12-02T06:00:00.000Z'}));
  try{await fill(page,2000);await page.click('#vc-take-cpn button:has-text("Reactivate and apply")');await make(page);
    const r=await state(page);assert.equal(r.c.price,1950);assert.deepEqual(page.errors,[]);}finally{await page.close2();}
});
T("Bill page: Don't use, Use it, and a typed code",async()=>{
  const {page}=await start();
  try{
    await page.evaluate(ph=>{vcPayCloseTake();showPage('invoice',document.getElementById('bnav-invoice'));vcFormMode('online');
      items=[{id:1,prodNo:'',desc:'Unstitched Suit',hsn:'540754',qty:1,unitPrice:2000,discType:'rs',discVal:''}];itemId=1;renderItems();
      document.getElementById('c-whatsapp').value=ph;vcCpnFormCheck();recalc();},PH);
    const amt=()=>page.evaluate(()=>(vcCpnFormFinal()||{amt:0}).amt);
    assert.equal(await amt(),50);
    await page.click('#vc-cpn-form button:has-text("Don\'t use")');assert.equal(await amt(),0);
    await page.click('#vc-cpn-form button:has-text("Use it")');assert.equal(await amt(),50);
    await page.click('#vc-cpn-form button:has-text("Don\'t use")');
    await page.click('#vc-cpn-form summary');await page.fill('#form-cpn-code','VC-50-AAAA');await page.click('#vc-cpn-form details button');
    assert.equal(await amt(),50);assert.deepEqual(page.errors,[]);
  }finally{await page.close2();}
});
T('Every button name the coupon box can build has a function behind it',async()=>{
  const {page}=await start();
  try{assert.deepEqual(await page.evaluate(()=>['Form','Take'].flatMap(w=>['Off','On','React','Code'].map(a=>'vc'+w+'Cpn'+a)).filter(n=>typeof window[n]!=='function')),[]);}finally{await page.close2();}
});
(async()=>{let pass=0,fail=0;
  for(const t of tests){try{await t.f();pass++;console.log('PASS',t.n);}catch(e){fail++;console.log('FAIL',t.n,'\n   ',e.message.split('\n')[0]);}}
  console.log(`\n${pass} passed, ${fail} failed`);process.exit(fail?1:0);})();
