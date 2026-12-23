// v14.84.0: cash on a cancelled bill is released; an edited bill total offers to change the cash.
const {makeBackend,openApp,waitIdle}=require('./harness');
const assert=require('assert');
const NOW=Date.now(),iso=ms=>new Date(ms).toISOString();
const UTR='633912345678',CK='M1765350000000123';
const TODAY=new Date().toISOString().slice(0,10);
const T0=iso(NOW-3600e3);
// Bill of Supply (not GST, so its total can be edited): ₹1,000 = ₹500 UPI + ₹500 cash
const INV={id:'I1',invNo:'INV-001',invDate:TODAY,grandTotal:1000,shipping:0,discount:0,payRefs:UTR,payCash:500,payUpi:500,invoiceStatus:'Active',custName:'Asha',custState:'Punjab',isIntra:true,isGST:false,
  dispatchMethod:'walkin',itemsArr:[{id:1,prodNo:'',desc:'Unstitched Suit',hsn:'540754',qty:1,unitPrice:1000,discType:'rs',discVal:'',disc:0}],updatedAt:T0,invUpdatedAt:T0};
function seed(extra={}){return Object.assign({
  vc_inv:[INV],vc_pay_claims:[],
  vc_bank_alerts:[{id:UTR,utr:UTR,amount:500,txnAt:T0,payer:'X',src:'sms'}],
  vc_pay_recs:[{id:'U'+UTR,utr:UTR,invId:'I1',invNo:'INV-001'},{id:'U'+CK,utr:CK,amount:500,mode:'cash',src:'manual',invId:'I1',invNo:'INV-001',at:T0,notSale:false}],
  vc_s:{address:'Addr 1',phone:'9999999999',bizName:'Test Biz',upiId:'x@upi',upiName:'Test',gstin:'03ABCDE1234F1Z5',gstEnabled:true}
},extra);}
const tests=[];const T=(n,f)=>tests.push({n,f});
async function start(sd,vp){
  sd=sd||seed();
  const be=makeBackend();
  be.sheets.Invoices=sd.vc_inv.map(x=>Object.assign({},x));be.sheets.PayClaims=sd.vc_pay_claims;be.sheets.PayRecs=sd.vc_pay_recs.map(x=>Object.assign({},x));be.sheets.BankAlerts=sd.vc_bank_alerts;
  const page=await openApp(be,sd);
  if(vp)await page.setViewportSize(vp);
  await page.waitForTimeout(1500);await waitIdle(page,60000);
  await page.evaluate(()=>vcPayPull(true));await page.waitForTimeout(300);
  return {be,page};
}
const confirmOpen=p=>p.evaluate(()=>document.getElementById('confirm-modal').classList.contains('open'));
const state=p=>p.evaluate(()=>{const v=vcPayViewNow(),i=invoices.find(x=>x.id==='I1');
  return{ns:v.notSale.map(x=>x.utr+':'+x.nsReason),done:v.done.map(r=>r.key),paid:payInvPaid(i,v),cash:payCashAmt(i.payCash),
    recs:payRecs.filter(r=>r.mode==='cash'&&!(r.notSale===true||r.notSale==='true')).map(r=>r.amount)};});
async function setStatus(p,st){await p.evaluate(s=>_applyInvoiceStatus(invoices.find(x=>x.id==='I1'),s,{restore:true,out:true}),st);await p.waitForTimeout(400);}
async function editTotal(p,disc){
  await p.evaluate(()=>{const i=salesFiltered.findIndex(x=>x.id==='I1');if(i<0){renderSales();}editInvoiceByIdx(salesFiltered.findIndex(x=>x.id==='I1'));});
  await p.waitForTimeout(300);
  await p.fill('#edit-discount',String(disc));
  await p.evaluate(()=>{window.__e=saveInvoiceEdit();});await p.waitForTimeout(600);
}

// ── unit ──
T('Unit: a cash payment on a void bill counts as "Bill cancelled", UPI is unchanged',async()=>{
  const {page}=await start();
  try{
    const r=await page.evaluate(([u,ck])=>{
      const recs=[{utr:u,invId:'I1'},{utr:ck,amount:500,mode:'cash',src:'manual',invId:'I1',at:'2026-12-10T10:00:00Z'}];
      const al=[{utr:u,amount:500,txnAt:'2026-12-10T10:00:00Z'}];
      const a=payView(al,recs,[],Date.now()),b=payView(al,recs,[],Date.now(),new Set(['I1']));
      return{a:a.notSale.length,b:b.notSale.map(x=>x.utr+':'+x.nsReason),bDone:b.done.map(x=>x.key)};},[UTR,CK]);
    assert.equal(r.a,0);assert.deepEqual(r.b,[CK+':billvoid']);assert.deepEqual(r.bDone,['U:'+UTR],'UPI stays with the bill as before');
  }finally{await page.close2();}
});

// ── cancel / return / reactivate ──
T('Cancel a bill: its cash leaves the Billed list and shows under Not a sale as "Bill cancelled or returned", no Undo',async()=>{
  const {page}=await start();
  try{
    let s=await state(page);assert.deepEqual(s.ns,[]);assert.equal(s.paid,1000);
    await setStatus(page,'Cancelled');
    s=await state(page);assert.deepEqual(s.ns,[CK+':billvoid']);assert.ok(!s.done.includes('U:'+CK));
    await page.evaluate(()=>showSubPage('payments'));await page.waitForTimeout(500);
    const html=await page.evaluate(()=>document.body.innerHTML);
    assert.ok(/Bill cancelled or returned/.test(html),'reason shown');
    assert.ok(!html.includes("vcPayNotSaleUndo('"+'M1765350000000123'+"')"),'no Undo for it');
  }finally{await page.close2();}
});
T('Reactivate the bill: the cash counts again (paid ₹1,000)',async()=>{
  const {page}=await start();
  try{
    await setStatus(page,'Cancelled');await setStatus(page,'Active');
    const s=await state(page);assert.deepEqual(s.ns,[]);assert.equal(s.paid,1000);
  }finally{await page.close2();}
});
T('Returned bill: same as cancelled; works on another phone too (nothing extra to sync)',async()=>{
  const sd=seed({vc_inv:[Object.assign({},INV,{invoiceStatus:'Returned'})]});
  const {page}=await start(sd);
  try{const s=await state(page);assert.deepEqual(s.ns,[CK+':billvoid']);}finally{await page.close2();}
});

// ── edit total ──
T('Edit: total ₹1,000 → ₹900 asks to change cash ₹500 → ₹400; Yes updates bill and payment',async()=>{
  const {be,page}=await start();
  try{
    await editTotal(page,100);
    assert.ok(await confirmOpen(page),'asks');
    const body=await page.textContent('#confirm-modal-body');
    assert.ok(/1,000\.00/.test(body)&&/900\.00/.test(body)&&/500\.00/.test(body)&&/400\.00/.test(body),body);
    await page.click('#confirm-modal-ok');await page.waitForTimeout(800);
    const s=await state(page);assert.equal(s.cash,400);assert.deepEqual(s.recs,[400]);assert.equal(s.paid,900);
    assert.equal(await page.evaluate(()=>payPaidLine(invoices.find(x=>x.id==='I1'))),'Paid ₹500.00 by UPI (Ref '+UTR+') + ₹400.00 cash');
    await page.evaluate(()=>vcxPush());await page.waitForTimeout(1500);
    assert.equal(parseFloat(be.sheets.PayRecs.find(r=>r.utr===CK).amount),400,'synced');
  }finally{await page.close2();}
});
T('Edit: total up to ₹1,200 and Yes adds ₹200 cash (₹700 in all)',async()=>{
  const {page}=await start();
  try{
    await page.evaluate(()=>{const i=invoices.find(x=>x.id==='I1');i.itemsArr[0].unitPrice=1200;});
    await editTotal(page,0);
    assert.ok(await confirmOpen(page));await page.click('#confirm-modal-ok');await page.waitForTimeout(800);
    const s=await state(page);assert.equal(s.cash,700);assert.equal(s.recs.reduce((a,b)=>a+b,0),700);assert.equal(s.paid,1200);
  }finally{await page.close2();}
});
T('Edit: No keeps the cash as it was; the edit itself is still saved',async()=>{
  const {page}=await start();
  try{
    await editTotal(page,100);
    assert.ok(await confirmOpen(page));await page.click('#confirm-modal-cancel');await page.waitForTimeout(800);
    const s=await state(page);assert.equal(s.cash,500);assert.deepEqual(s.recs,[500]);
    assert.equal(await page.evaluate(()=>invoices.find(x=>x.id==='I1').grandTotal),900);
  }finally{await page.close2();}
});
T('Edit: total unchanged, or a bill with no cash: no question',async()=>{
  const {page}=await start();
  try{
    await editTotal(page,0);assert.ok(!(await confirmOpen(page)));
    const sd=seed({vc_inv:[Object.assign({},INV,{payCash:0,payUpi:0})],vc_pay_recs:[{id:'U'+UTR,utr:UTR,invId:'I1',invNo:'INV-001'}]});
    const b=await start(sd);
    try{await editTotal(b.page,100);assert.ok(!(await confirmOpen(b.page)));}finally{await b.page.close2();}
  }finally{await page.close2();}
});

// ── security ──
T('Security: a bill number with code shows as text in the Not a sale list',async()=>{
  const bad='<img src=x onerror=window.__x=1>';
  const sd=seed({vc_inv:[Object.assign({},INV,{invoiceStatus:'Cancelled',invNo:bad})],
    vc_pay_recs:[{id:'U'+CK,utr:CK,amount:500,mode:'cash',src:'manual',invId:'I1',invNo:bad,at:T0,notSale:false}]});
  const {page}=await start(sd);
  try{
    await page.evaluate(()=>showSubPage('payments'));await page.waitForTimeout(500);
    assert.equal(await page.evaluate(()=>window.__x),undefined);
    assert.deepEqual(page.errors,[]);
  }finally{await page.close2();}
});

// ── sizes ──
for(const vp of [{width:390,height:844},{width:1280,height:800}])
  T('Layout '+vp.width+'px: Payments page with a cancelled bill\'s cash, no sideways scroll',async()=>{
    const {page}=await start(null,vp);
    try{
      await setStatus(page,'Cancelled');
      await page.evaluate(()=>showSubPage('payments'));await page.waitForTimeout(500);
      assert.ok(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth+1));
      assert.deepEqual(page.errors,[]);
    }finally{await page.close2();}
  });

(async()=>{
  let pass=0,fail=0;
  for(const t of tests){
    try{await t.f();pass++;console.log('PASS',t.n);}
    catch(e){fail++;console.log('FAIL',t.n,'\n   ',(e&&e.message||String(e)).split('\n')[0]);}
  }
  console.log('\n'+pass+' passed, '+fail+' failed of '+tests.length);
  process.exit(fail?1:0);
})();
