// v14.83.0: split Cash + UPI payment on one bill.
const {makeBackend,openApp,waitIdle}=require('./harness');
const assert=require('assert');
const NOW=Date.now(),iso=ms=>new Date(ms).toISOString();
const UTR='633912345678',UTR2='633912345679';
function seed(extra={}){return Object.assign({
  vc_pay_claims:[],vc_pay_recs:[],
  // a ₹500 UPI payment received, not linked to anything
  vc_bank_alerts:[{id:UTR,utr:UTR,amount:500,txnAt:iso(NOW-3600e3),payer:'X',src:'sms'}],
  vc_s:{address:'Addr 1',phone:'9999999999',bizName:'Test Biz',upiId:'x@upi',upiName:'Test',gstin:'03ABCDE1234F1Z5',gstEnabled:true}
},extra);}
const tests=[];const T=(n,f)=>tests.push({n,f});
async function start(sd,vp){
  sd=sd||seed();
  const be=makeBackend();
  be.sheets.PayClaims=sd.vc_pay_claims;be.sheets.PayRecs=sd.vc_pay_recs;be.sheets.BankAlerts=sd.vc_bank_alerts;
  if(sd.vc_inv)be.sheets.Invoices=sd.vc_inv.map(x=>Object.assign({},x));
  const page=await openApp(be,sd);
  if(vp)await page.setViewportSize(vp);
  await page.waitForTimeout(1500);await waitIdle(page,60000);
  await page.evaluate(()=>vcPayPull(true));await page.waitForTimeout(300);
  return {be,page};
}
async function U(name,fn){T(name,async()=>{const {page}=await start();try{await fn(page);}finally{await page.close2();}});}
// Fill a walk-in bill for ₹1,000 on the bill page.
async function walkBill(page,price=1000){
  await page.evaluate(p=>{showPage('invoice',document.getElementById('bnav-invoice'));vcFormMode('walk');
    items=[{id:1,prodNo:'',desc:'Unstitched Suit',hsn:'540754',qty:1,unitPrice:p,discType:'rs',discVal:''}];itemId=1;
    renderItems();document.getElementById('c-state').value='Punjab';recalc();},price);
  await page.waitForTimeout(200);
}
const confirmOpen=p=>p.evaluate(()=>document.getElementById('confirm-modal').classList.contains('open'));
async function genAndSettle(page){
  await page.evaluate(()=>{window.__gen=generateInvoice();});
  await page.waitForTimeout(700);
}
const lastInv=p=>p.evaluate(()=>{const i=invoices[invoices.length-1];return i?JSON.parse(JSON.stringify(i)):null;});
const noOverflow=p=>p.evaluate(()=>document.documentElement.scrollWidth<=innerWidth+1);

// ── unit ──
U('Cash amount box: numbers only, 0 for junk, negative or too big, rounded to paise',async p=>{
  const r=await p.evaluate(()=>[payCashAmt('500'),payCashAmt(''),payCashAmt(-1),payCashAmt('abc'),payCashAmt(1e7),payCashAmt(500.555),payCashAmt('<img src=x>'),payCashAmt(null),payCashAmt('1e3')]);
  assert.deepEqual(r,[500,0,0,0,0,500.56,0,0,1000]);
});
U('Printed line: UPI + cash, cash only, UPI only (unchanged), junk cash ignored',async p=>{
  const r=await p.evaluate(u=>[
    payPaidLine({payRefs:u,payCash:500,payUpi:500}),
    payPaidLine({payCash:1000}),
    payPaidLine({payRefs:u}),
    payPaidLine({payRefs:u,payCash:'abc'}),
    payPaidLine({payRefs:u,payCash:500}),
    payPaidLine({payRefs:'<script>',payCash:0}),
    payPaidLine(null)],UTR);
  assert.equal(r[0],'Paid ₹500.00 by UPI (Ref '+UTR+') + ₹500.00 cash');
  assert.equal(r[1],'Paid ₹1,000.00 cash');
  assert.equal(r[2],'Paid by UPI, Ref '+UTR);
  assert.equal(r[3],'Paid by UPI, Ref '+UTR);
  assert.equal(r[4],'Paid by UPI (Ref '+UTR+') + ₹500.00 cash');
  assert.equal(r[5],'');assert.equal(r[6],'');
});
U('Sales Book remark shows UPI and cash',async p=>{
  const r=await p.evaluate(u=>[sbInvoiceEntry({id:'I1',invNo:'VC/1',invDate:'2026-12-10',grandTotal:1000,custName:'A',payRefs:u,payCash:500,payUpi:500}).remarks,
    sbInvoiceEntry({id:'I2',invNo:'VC/2',invDate:'2026-12-10',grandTotal:1000,custName:'A',payRefs:u}).remarks],UTR);
  assert.equal(r[0],'UPI ₹500.00 Ref '+UTR+' + Cash ₹500.00');
  assert.equal(r[1],'UPI Ref '+UTR,'old bills unchanged');
});
U('Sale with cash taken: waits for the UPI part, then is fully paid when it arrives',async p=>{
  const r=await p.evaluate(()=>{
    const c={id:'C9',price:500,amount:499.97,cash:500,status:'open',createdAt:new Date(Date.now()-7200e3).toISOString()};
    const cashRec={id:'UM1',utr:'M1765350000000123',amount:500,mode:'cash',src:'manual',claimId:'C9',takeCash:true,at:'2026-12-10T12:00:00+05:30'};
    const v1=payView([],[cashRec],[c],Date.now());
    const alert={utr:'633900000001',amount:499.97,txnAt:new Date().toISOString(),src:'sms'};
    const m=payMatch([alert],[cashRec],[c]);
    const v2=payView([alert],[cashRec].concat(m.map(x=>({id:'U'+x.utr,utr:x.utr,claimId:x.claimId}))),[c],Date.now());
    const pm=payView([],[cashRec],[Object.assign({},c,{paidMark:'bank'})],Date.now());
    return{w1:v1.waiting.map(x=>x.id),paid1:v1.waiting[0]&&v1.waiting[0]._paid,m:m.map(x=>x.claimId),b2:v2.toBill.map(x=>x.key),paid2:v2.toBill[0]&&v2.toBill[0].paid,
      pmPaid:pm.toBill[0]&&pm.toBill[0].paid};
  });
  assert.deepEqual(r.w1,['C9']);assert.equal(r.paid1,500);
  assert.deepEqual(r.m,['C9'],'bank alert still matches the sale by itself');
  assert.deepEqual(r.b2,['C:C9']);assert.equal(r.paid2,999.97);
  assert.equal(r.pmPaid,999.97,'marked paid by hand = UPI amount + cash');
});
U('Old sale without cash: unchanged (one payment covers it)',async p=>{
  const r=await p.evaluate(()=>{const c={id:'C8',price:800,amount:799.97,status:'open',createdAt:new Date(Date.now()-7200e3).toISOString()};
    const a={utr:'633900000002',amount:799.97,txnAt:new Date().toISOString()};
    return payMatch([a],[],[c]).map(x=>x.claimId);});
  assert.deepEqual(r,['C8']);
});

// ── integration: bill page ──
T('Bill page: link ₹500 UPI + type ₹500 cash = no warning, bill fully paid, cash saved and synced',async()=>{
  const {be,page}=await start();
  try{
    await walkBill(page);
    assert.ok(await page.isVisible('#vc-pay-cash'),'cash box on the bill page');
    await page.evaluate(()=>{const r=vcPayViewNow().toBill[0];vcPayLinkHere(r.key);});
    await page.fill('#vc-pay-cash','500');await page.waitForTimeout(200);
    const sum=await page.textContent('#summary-box');
    assert.ok(/UPI ₹500\.00 \+ Cash ₹500\.00/.test(sum),sum);
    await genAndSettle(page);
    assert.ok(!(await confirmOpen(page)),'no "Bill is more than the payment" question');
    const inv=await lastInv(page);
    assert.equal(inv.grandTotal,1000);assert.equal(inv.payCash,500);assert.equal(inv.payUpi,500);assert.equal(inv.payRefs,UTR);
    const st=await page.evaluate(id=>{const v=vcPayViewNow();return{paid:payInvPaid({id},v),open:_payOpenBills(v).length,
      cash:payRecs.filter(r=>r.mode==='cash'&&String(r.invId)===String(id)).length,box:document.getElementById('vc-pay-cash').value};},inv.id);
    assert.equal(st.paid,1000);assert.equal(st.open,0,'not under Part-paid bills');assert.equal(st.cash,1);assert.equal(st.box,'','box cleared for the next bill');
    await page.waitForTimeout(2500);await page.evaluate(()=>vcxPush());await page.waitForTimeout(1500);
    assert.ok((be.sheets.PayRecs||[]).some(r=>r.mode==='cash'&&String(r.invId)===String(inv.id)),'cash part reaches the sheet');
  }finally{await page.close2();}
});
T('Bill page: cash only (no UPI) records cash and prints "Paid ₹1,000.00 cash"',async()=>{
  const {page}=await start();
  try{
    await walkBill(page);await page.fill('#vc-pay-cash','1000');
    await genAndSettle(page);assert.ok(!(await confirmOpen(page)));
    const inv=await lastInv(page);assert.equal(inv.payCash,1000);assert.ok(!inv.payUpi);
    const html=await page.evaluate(i=>buildInvoiceHTML?buildInvoiceHTML(i):'',inv).catch(()=>'');
    if(html)assert.ok(html.includes('Paid ₹1,000.00 cash'),'printed on the bill');
    else assert.equal(await page.evaluate(i=>payPaidLine(i),inv),'Paid ₹1,000.00 cash');
  }finally{await page.close2();}
});
T('Bill page: UPI + cash still short asks first; Cancel saves nothing',async()=>{
  const {page}=await start();
  try{
    await walkBill(page);
    await page.evaluate(()=>{const r=vcPayViewNow().toBill[0];vcPayLinkHere(r.key);});
    await page.fill('#vc-pay-cash','300');
    const n=await page.evaluate(()=>invoices.length);
    await genAndSettle(page);
    assert.ok(await confirmOpen(page),'asks: bill is more than the payment');
    const body=await page.textContent('#confirm-modal-body');assert.ok(/800\.00/.test(body),body);
    await page.click('#confirm-modal-cancel');await page.waitForTimeout(400);
    assert.equal(await page.evaluate(()=>invoices.length),n);
    assert.equal(await page.evaluate(()=>payRecs.filter(r=>r.mode==='cash').length),0);
  }finally{await page.close2();}
});
T('Bill page: a typed cash amount stays when switching customer tabs',async()=>{
  const {page}=await start();
  try{
    await walkBill(page);await page.fill('#vc-pay-cash','250');
    const s=await page.evaluate(()=>{vcTabSaveNow();const a=vcTabSnap();_vcPayCash=0;vcTabApply(a);return document.getElementById('vc-pay-cash').value;});
    assert.equal(s,'250');
  }finally{await page.close2();}
});

// ── integration: Take payment ──
T('Take payment: ₹1,000 with ₹500 cash makes a QR for under ₹500 and records the cash',async()=>{
  const {be,page}=await start();
  try{
    await page.evaluate(()=>vcPayOpenTake({noClip:true}));await page.waitForFunction(()=>document.activeElement&&document.activeElement.id==='vc-take-phone'); // the app puts the cursor there after 50 ms
    assert.ok(await page.isVisible('#vc-take-cash'),'cash box in Take payment');
    await page.fill('#vc-take-price','1000');await page.fill('#vc-take-cash','500');
    await page.click('#vc-take-make');await page.waitForTimeout(1200);
    const r=await page.evaluate(()=>{const c=payClaims[payClaims.length-1];const v=vcPayViewNow();
      return{c:JSON.parse(JSON.stringify(c)),amt:document.getElementById('vc-take-amount').textContent,
        cash:payRecs.filter(x=>String(x.claimId)===String(c.id)&&x.mode==='cash').map(x=>x.amount),w:v.waiting.map(x=>x.id),
        head:document.getElementById('vc-take-cashnote')?document.getElementById('vc-take-cashnote').textContent:''};});
    assert.ok(r.c.amount<500&&r.c.amount>=495,'QR amount '+r.c.amount);
    assert.equal(r.c.cash,500);assert.deepEqual(r.cash,[500]);assert.ok(r.w.includes(r.c.id),'waits for the UPI part');
    assert.ok(/500/.test(r.head),'shows cash taken: '+r.head);
    // the bank alert for the QR amount arrives
    const id=r.c.id,amt=r.c.amount;
    await page.evaluate(([amt])=>{const a={id:'633900000003',utr:'633900000003',amount:amt,txnAt:new Date().toISOString(),payer:'Y',src:'sms'};
      bankAlerts.push(a);vcPayAutoMatch();},[amt]);
    const v=await page.evaluate(id=>{const r=vcPayViewNow().toBill.find(x=>x.key==='C:'+id);return r?r.paid:null;},id);
    assert.equal(v,Math.round((amt+500)*100)/100,'fully paid');
    // Bill on it: the bill carries the cash
    await page.evaluate(id=>vcPayStartBill('C:'+id),id);await page.waitForTimeout(400);
    const card=await page.textContent('#vc-paylink-card');assert.ok(/Cash/.test(card)&&/500/.test(card),card);
    await page.evaluate(()=>{vcFormMode('walk');items=[{id:1,prodNo:'',desc:'Unstitched Suit',hsn:'540754',qty:1,unitPrice:1000,discType:'rs',discVal:''}];itemId=1;renderItems();document.getElementById('c-state').value='Punjab';recalc();});
    await genAndSettle(page);
    if(await confirmOpen(page)){await page.click('#confirm-modal-ok');await page.waitForTimeout(700);} // paise adjustment is within the app's own gap: no ask expected
    const inv=await lastInv(page);
    assert.equal(inv.payCash,500);assert.equal(inv.payUpi,amt);assert.equal(inv.grandTotal,Math.round((amt+500)*100)/100);
    assert.ok(be.sheets.PayClaims.some(c=>c.id===id&&String(c.cash)==='500'||c.cash===500),'cash saved with the sale on the sheet');
  }finally{await page.close2();}
});
T('Take payment: cash equal to or above the price is refused',async()=>{
  const {page}=await start();
  try{
    await page.evaluate(()=>vcPayOpenTake({noClip:true}));await page.waitForFunction(()=>document.activeElement&&document.activeElement.id==='vc-take-phone'); // the app puts the cursor there after 50 ms
    const n=await page.evaluate(()=>payClaims.length);
    await page.fill('#vc-take-price','1000');await page.fill('#vc-take-cash','1000');
    await page.click('#vc-take-make');await page.waitForTimeout(800);
    assert.equal(await page.evaluate(()=>payClaims.length),n,'no sale made');
  }finally{await page.close2();}
});
T('+ Payment cash for a bill already made updates the printed line',async()=>{
  const inv={id:'I7',invNo:'VC/7',invDate:new Date().toISOString().slice(0,10),grandTotal:1000,payRefs:UTR,invoiceStatus:'Active',custName:'A',isGST:false,updatedAt:iso(NOW-3600e3),invUpdatedAt:iso(NOW-3600e3)};
  const sd=seed({vc_inv:[inv],vc_pay_recs:[{id:'U'+UTR,utr:UTR,invId:'I7',invNo:'VC/7'}]});
  const {page}=await start(sd);
  try{
    await page.evaluate(()=>vcPayAddPart('I:I7'));
    await page.fill('#vc-part-amt','500');await page.selectOption('#vc-part-mode','cash');
    await page.evaluate(()=>vcPayAddPartSave());await page.waitForTimeout(300);
    const r=await page.evaluate(()=>{const i=invoices.find(x=>x.id==='I7');return{cash:i.payCash,line:payPaidLine(i),open:_payOpenBills(vcPayViewNow()).length};});
    assert.equal(r.cash,500);assert.equal(r.line,'Paid by UPI (Ref '+UTR+') + ₹500.00 cash');assert.equal(r.open,0);
  }finally{await page.close2();}
});
T('Sync: payCash and payUpi from the sheet reach this phone',async()=>{
  const inv={id:'I8',invNo:'VC/8',invDate:'2026-12-09',grandTotal:1000,invoiceStatus:'Active',custName:'A',isGST:false,updatedAt:iso(NOW-86400e3),invUpdatedAt:iso(NOW-86400e3)};
  const sd=seed({vc_inv:[inv]});
  const be=makeBackend();be.sheets.Invoices=[Object.assign({},inv,{payCash:500,payUpi:500,payRefs:UTR,invUpdatedAt:iso(NOW-60e3),updatedAt:iso(NOW-60e3)})];
  const page=await openApp(be,sd);
  try{
    await page.waitForTimeout(1500);await waitIdle(page,60000);
    const r=await page.evaluate(()=>{const i=invoices.find(x=>x.id==='I8');return[parseFloat(i.payCash),parseFloat(i.payUpi)];});
    assert.deepEqual(r,[500,500]);
  }finally{await page.close2();}
});

// ── security ──
T('Security: code typed in the cash box is never run or shown; a sheet payCash with code is ignored',async()=>{
  const {page}=await start();
  try{
    await walkBill(page);
    await page.evaluate(()=>{const e=document.getElementById('vc-pay-cash');e.value='';});
    await page.type('#vc-pay-cash','<img src=x onerror=window.__x=1>').catch(()=>{});
    await page.evaluate(()=>recalc());
    const r=await page.evaluate(()=>({x:window.__x,line:payPaidLine({payCash:'<img src=x onerror=alert(1)>',payRefs:''}),
      card:document.getElementById('vc-paylink-card').innerHTML.includes('onerror')}));
    assert.equal(r.x,undefined);assert.equal(r.line,'');assert.equal(r.card,false);
  }finally{await page.close2();}
});

// ── phone and computer sizes ──
for(const vp of [{width:390,height:844},{width:1280,height:800}])
  T('Layout '+vp.width+'px: cash box visible, no sideways scroll (bill page and Take payment)',async()=>{
    const {page}=await start(null,vp);
    try{
      await walkBill(page);
      await page.locator('#vc-pay-cash').scrollIntoViewIfNeeded();
      const b=await page.locator('#vc-pay-cash').boundingBox();assert.ok(b&&b.width>=80&&b.x>=0&&b.x+b.width<=vp.width,'cash box fits '+JSON.stringify(b));
      assert.ok(await noOverflow(page));
      await page.evaluate(()=>vcPayOpenTake({noClip:true}));await page.waitForTimeout(200);
      const c=await page.locator('#vc-take-cash').boundingBox();assert.ok(c&&c.x>=0&&c.x+c.width<=vp.width,'take cash box fits');
      assert.ok(await noOverflow(page));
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
