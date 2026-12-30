// v15.70.0: Exchange button. Old bill > Exchange > new bill with the credit; credit note, stock, status and new bill saved together.
const {makeBackend,openApp,waitIdle}=require('./harness');
const assert=require('assert');
const day=n=>{const d=new Date(Date.now()+5.5*36e5+n*864e5);return d.toISOString().slice(0,10);};
const T0=day(0),D8=day(-8);
const S0={address:'Shop 12',phone:'9999999999',bizName:'T',upiId:'x@upi',upiName:'T',gstin:'03ABCDE1234F1Z5',gstEnabled:true,gstStartDate:'2026-04-01'};
const REF='633900000001',REF2='633900000002';
const line=(o)=>Object.assign({prodNo:'',desc:'Suit A',hsn:'511211',qty:1,unitPrice:1295,costPrice:800,discType:'rs',discVal:'',disc:0,spill:[]},o||{});
const fy=(()=>{const y=+T0.slice(0,4),m=+T0.slice(5,7),a=m>=4?y:y-1;return a+'-'+String(a+1).slice(2);})();
const OLD=o=>Object.assign({id:'I85',invNo:'INV/'+fy+'/085',invDate:D8,fy,isGST:true,custName:'Test Customer',custPhone:'9876500011',custWhatsapp:'9876500011',custAddress:'House 1, Test Road',custPin:'141002',custState:'Punjab',isIntra:true,
  dispatchMethod:'indiapost',shipping:50,shippingCost:60,discount:0,grandTotal:1345,suitsTotal:1295,costPrice:800,itemCount:1,itemsSummary:'Suit A',itemsArr:[line({prodNo:101})],invoiceStatus:'Active',status:'Pending',payMode:'Prepaid',payRefs:REF,channel:'WhatsApp',tracking:'CP000000085IN',invUpdatedAt:D8+'T05:00:00.000Z'},o||{});
const PROD=(n,q,o)=>Object.assign({prodNo:n,name:'Suit '+n,fabric:'Wool',cost:800,sellPrice:1495,qty:q,qtyOriginal:q+1,qtySold:1,updatedAt:D8+'T05:00:00.000Z'},o||{});
const pay=(ref,amt,inv)=>({alert:{id:ref,utr:ref,amount:amt,txnAt:D8+'T10:00:00+05:30',payer:'X',src:'sms'},rec:inv?{id:'U'+ref,utr:ref,amount:amt,invId:inv,invNo:'x',claimId:''}:null});
async function start(o){
  o=o||{};const invs=o.invs||[OLD()],pays=o.pays||[pay(REF,1345,'I85')],be=makeBackend();
  be.sheets.Settings=[Object.assign({id:'settings',updatedAt:'2026-01-01T00:00:00.000Z'},S0)];
  be.sheets.Invoices=invs.map(x=>JSON.parse(JSON.stringify(x)));be.sheets.Inventory=(o.prods||[PROD(101,0),PROD(102,3)]).map(x=>({...x}));
  be.sheets.CreditNotes=(o.cns||[]).map(x=>({...x}));
  be.sheets.BankAlerts=pays.map(p=>p.alert);be.sheets.PayRecs=pays.map(p=>p.rec).filter(Boolean);be.sheets.PayClaims=o.claims||[];
  if(o.coupons)be.sheets.Coupons=o.coupons;if(o.stkDate)be.stk=o.stkDate;
  const p=await openApp(be,Object.assign({vc_s:S0,vc_inv:be.sheets.Invoices,vc_stk:be.sheets.Inventory,vc_cn:be.sheets.CreditNotes,vc_bank_alerts:be.sheets.BankAlerts,vc_pay_recs:be.sheets.PayRecs,vc_pay_claims:be.sheets.PayClaims},o.seed||{}));
  await p.waitForTimeout(1300);await waitIdle(p,60000);
  await p.evaluate(()=>{window.print=()=>{};window.open=()=>null;checkReviewPopup=()=>{};document.querySelectorAll('.modal-bg.open').forEach(x=>x.classList.remove('open'));window.__toast=[];const t=toast;window.toast=toast=(m,d)=>{__toast.push(String(m));t(m,d);};});
  p.be=be;return p;
}
const tests=[];
const U=(n,o,f)=>tests.push({n,f:async()=>{const p=await start(o);try{await f(p);assert.deepEqual(p.errors,[]);}finally{await p.close2();}}});
const J=(p,f,a)=>p.evaluate(f,a);
const st=(p,id='I85')=>J(p,id=>{const i=invoices.find(x=>x.id===id);return{inv:JSON.parse(JSON.stringify(i)),cn:JSON.parse(JSON.stringify(creditNotes)),stk:Object.fromEntries(inventory.map(x=>[x.prodNo,[+x.qty,+x.qtySold]])),n:invoices.length,last:JSON.parse(JSON.stringify(invoices[invoices.length-1]))};},id);
const openEx=(p,id='I85')=>J(p,id=>{document.querySelectorAll('.modal-bg.open').forEach(x=>x.classList.remove('open'));showPage('sales',document.getElementById('bnav-sales'));renderSales();vcExOpen(invoices.find(x=>x.id===id));},id);
const go=async(p,sel)=>{const n=await p.$$eval('#confirm-modal.open',x=>x.length);await p.click(sel);await p.waitForTimeout(150);};
// the form: a new suit at a price
const suit=(p,price,o)=>J(p,([price,o])=>{Object.assign(items[0],{desc:'New Suit',unitPrice:price,hsn:'580137',qty:1,costPrice:900},o||{});_shipManual=true;document.getElementById('shipping').value=String((o&&o.ship)||0);renderItems();recalc();},[price,o]);
const gen=async(p,answers)=>{ // answers: 'y'/'n' for each question asked
  const asked=[];const g=J(p,()=>{window.__gen=null;generateInvoice().then(()=>{window.__gen=1;},e=>{window.__gen='E '+e.message;});});await g;
  for(let k=0;k<60;k++){await p.waitForTimeout(100);
    const s=await J(p,()=>({done:window.__gen,ask:document.getElementById('confirm-modal').classList.contains('open')?document.getElementById('confirm-modal-title').textContent+' | '+document.getElementById('confirm-modal-body').textContent:''}));
    if(s.ask){asked.push(s.ask);const a=(answers||[]).shift()||'y';await p.click(a==='y'?'#confirm-modal-ok':'#confirm-modal-cancel');continue;}
    if(s.done){if(s.done!==1)throw new Error(s.done);break;}}
  await p.waitForTimeout(200);return asked;};
const bill=(p,id)=>J(p,id=>{const i=id?invoices.find(x=>x.id===id):invoices[invoices.length-1];const d=document.createElement('div');d.innerHTML=getInvHtml(i);const x=d.querySelector('[data-ex]');return{text:d.textContent.replace(/\s+/g,' '),ex:x?x.textContent.replace(/\s+/g,' '):''};},id);
const full=async(p,price,o)=>{await openEx(p);await p.click('#ex-go');await p.waitForTimeout(250);await suit(p,price,o);return gen(p);};

// ── 1. the main road ──
U('Whole exchange, new suit costs more: one Generate does it all',null,async p=>{
  await openEx(p);
  assert.match(await p.textContent('#vc-ex-modal'),/Suit A/);assert.match(await p.textContent('#ex-credit'),/₹1,295/);
  let s=await st(p);assert.equal(s.cn.length,0);assert.equal(s.inv.invoiceStatus,'Active');
  await p.click('#ex-go');await p.waitForTimeout(250);
  const f=await J(p,()=>['c-name','c-phone','c-address','c-pin','c-state'].map(i=>document.getElementById(i).value));
  assert.equal(f[0],'Test Customer');assert.match(f[1],/98765/);assert.equal(f[2],'House 1, Test Road');assert.equal(f[3],'141002');assert.equal(f[4],'Punjab');
  await suit(p,1495);
  assert.match(await p.textContent('#vc-ex-card'),/To collect\s*₹200/);
  s=await st(p);assert.equal(s.cn.length,0,'nothing changes before Generate');assert.deepEqual(s.stk[101],[0,1]);
  const asked=await gen(p);
  assert.equal(asked.length,1);assert.match(asked[0],/₹200/);
  s=await st(p);
  assert.equal(s.n,2);assert.equal(s.inv.invoiceStatus,'Returned');assert.deepEqual(s.stk[101],[1,0]);
  const c=s.cn[0],n=s.last;
  assert.equal(s.cn.length,1);assert.equal(c.creditAmount,1295);assert.equal(c.exCredit,1295);assert.equal(c.cnNo,'CN/'+fy+'/001');assert.equal(c.reason,'Return');assert.equal(c.refInvId,'I85');
  assert.equal(c.gstReversed,61.67,'5% only: no shipping in it');assert.equal(c.taxableReversed,1233.33);
  assert.equal(n.grandTotal,1495);assert.equal(n.discount,0);assert.equal(n.gstAmt,71.19);assert.equal(n.exCredit,1295);assert.equal(n.exInvNo,'INV/'+fy+'/085');assert.equal(n.exCnNo,c.cnNo);assert.equal(n.invDate,T0);
  const b=await bill(p);
  assert.match(b.ex,/Exchange against bill INV\/[\d-]+\/085 dated .*credit note CN\/[\d-]+\/001/);assert.match(b.ex,/credit for returned suit.*−₹1,295\.00/);assert.match(b.ex,/Difference to pay.*₹200\.00/);
  await p.waitForTimeout(600);
  assert.equal(p.be.sheets.CreditNotes.length,1);assert.equal(p.be.sheets.Invoices.length,2);assert.equal(p.be.sheets.Invoices.find(i=>i.id==='I85').invoiceStatus,'Returned');
});
U('Difference paid by UPI and linked: no question, bill says so, only the difference is new money',{pays:[pay(REF,1345,'I85'),pay(REF2,200)]},async p=>{
  await openEx(p);await p.click('#ex-go');await p.waitForTimeout(250);await suit(p,1495);
  await J(p,r=>vcPayLinkHere('U:'+r),REF2);
  assert.deepEqual(await gen(p),[]);
  const s=await st(p),b=await bill(p);
  assert.match(b.ex,new RegExp('Difference paid by UPI \\(Ref '+REF2+'\\) ?₹200\\.00'));assert.equal((b.text.match(/Paid by UPI/g)||[]).length,0);
  assert.equal(s.last.invDate,T0,'never dated before the credit note');
  const r=await J(p,()=>({paid:payInvPaid(invoices[1],vcPayViewNow()),open:_payOpenBills(vcPayViewNow()).length,rem:payBookRemark(invoices[1])}));
  assert.equal(r.paid,1495);assert.equal(r.open,0);assert.match(r.rem,/Exch.*085.*₹1,295.*UPI Ref/);assert.ok(r.rem.length<=90,r.rem);
});
U('Difference paid in cash; and UPI short by paise becomes the UPI adjustment as usual',{pays:[pay(REF,1345,'I85'),pay(REF2,199.97)]},async p=>{
  await openEx(p);await p.click('#ex-go');await p.waitForTimeout(250);await suit(p,1495);
  await J(p,r=>vcPayLinkHere('U:'+r),REF2);assert.deepEqual(await gen(p),[]);
  let s=await st(p);assert.equal(s.last.grandTotal,1494.97);assert.equal(s.last.qrAdj,0.03);assert.match((await bill(p)).ex,/Difference paid by UPI.*₹199\.97/);
});
U('Cash difference',null,async p=>{
  await openEx(p);await p.click('#ex-go');await p.waitForTimeout(250);await suit(p,1495);
  await J(p,()=>{_vcPayCash=200;});assert.deepEqual(await gen(p),[]);
  assert.match((await bill(p)).ex,/Difference paid in cash ?₹200\.00/);
});
U('New suit costs less: refund shown, marked paid, undone; same price: nothing to pay, no question',null,async p=>{
  assert.deepEqual(await full(p,1095),[]);
  let b=await bill(p);assert.match(b.ex,/Refund to customer ?₹200\.00/);
  const row=()=>J(p,()=>{showPage('sales',document.getElementById('bnav-sales'));renderSales();const c=document.querySelector('.card[data-sid="'+invoices[1].id+'"]');return{t:c.textContent,o:document.querySelector('.card[data-sid="I85"]').textContent,g:[...document.querySelectorAll('#sales-list h3')].map(x=>x.textContent)};});
  let r=await row();assert.match(r.t,/Refund ₹200 due/);assert.match(r.o,/Exchanged, new bill 0?86/);
  await J(p,()=>vcExRefundMark(invoices[1].id));r=await row();assert.match(r.t,/₹200 refunded/);
  await J(p,()=>vcExRefundMark(invoices[1].id));r=await row();assert.match(r.t,/Refund ₹200 due/);
});
U('Same price',null,async p=>{assert.deepEqual(await full(p,1295),[]);assert.match((await bill(p)).ex,/Nothing to pay ?₹0\.00/);});
U('Shipping on the new bill is part of the difference',null,async p=>{
  await openEx(p);await p.click('#ex-go');await p.waitForTimeout(250);await suit(p,1495,{ship:50});
  assert.match(await p.textContent('#vc-ex-card'),/To collect\s*₹250/);
});

// ── 2. credit ──
U('Shipping given back too: whole bill credited, exact GST, P&L no longer keeps that shipping',null,async p=>{
  const before=await J(p,()=>vcExShipBack(invoices[0]));assert.equal(before,0);
  await openEx(p);await p.click('#ex-ship');assert.match(await p.textContent('#ex-credit'),/₹1,345/);await p.click('#ex-go');await p.waitForTimeout(250);await suit(p,1345);await gen(p);
  const s=await st(p),c=s.cn[0];assert.equal(c.creditAmount,1345);assert.equal(c.exShip,50);assert.equal(c.gstReversed,69.30);
  const r=await J(p,()=>({b:vcExShipBack(invoices[0]),cs:_csAllocate(invoices[0]).reduce((a,x)=>a+x.charged,0)}));assert.equal(r.b,50);assert.equal(r.cs,0);
});
U('Discount and coupon on the old bill: credit is what was really paid',{invs:[OLD({discount:100.03,qrAdj:0.03,cpnAmt:50,cpnCode:'VC-50-ABCD',cpnId:'C1',grandTotal:1244.97})],pays:[pay(REF,1244.97,'I85')]},async p=>{
  await openEx(p);assert.match(await p.textContent('#ex-credit'),/₹1,194\.97/);
});
U('Money never received: asks; 0 gives no credit; the credit note is still for the full suit',{pays:[],invs:[OLD({payMode:'COD',payRefs:''})]},async p=>{
  await openEx(p);assert.ok(await p.$('#ex-recv'));
  await p.click('#ex-go');assert.ok(await J(p,()=>document.getElementById('vc-ex-modal').classList.contains('open')),'must be answered');
  await p.fill('#ex-recv','0');assert.match(await p.textContent('#ex-credit'),/₹0/);
  await p.click('#ex-go');await p.waitForTimeout(250);await suit(p,1495);assert.match(await p.textContent('#vc-ex-card'),/To collect\s*₹1,495/);
  await gen(p);const s=await st(p);assert.equal(s.cn[0].creditAmount,1295);assert.equal(s.cn[0].exCredit,0);assert.equal(s.last.exCredit,0);
  const b=await bill(p);assert.match(b.ex,/Exchange against bill/);assert.doesNotMatch(b.ex,/Less:/);
});
U('Part paid, too much typed, junk typed',{pays:[pay(REF,500,'I85')]},async p=>{
  await openEx(p);
  await p.fill('#ex-recv','500');assert.match(await p.textContent('#ex-credit'),/₹450/,'500 less the shipping of 50 kept');
  await p.fill('#ex-recv','999999');assert.match(await p.textContent('#ex-credit'),/₹1,295/);
  await p.fill('#ex-recv','-5');await p.click('#ex-go');assert.ok(await J(p,()=>document.getElementById('vc-ex-modal').classList.contains('open')));
});

// ── 3. part returns ──
const TWO=o=>OLD(Object.assign({itemsArr:[line({prodNo:101}),line({prodNo:102,desc:'Suit B',hsn:'520852',unitPrice:1000,costPrice:600,qty:2})],suitsTotal:3295,grandTotal:3345,costPrice:2000},o||{}));
U('One of three pieces comes back: bill stays active, only that piece in stock, cost and coupon money follow',{invs:[TWO()],pays:[pay(REF,3345,'I85')]},async p=>{
  const print0=(await bill(p,'I85')).text;
  await openEx(p);
  await J(p,()=>{vcExTick(0,0);vcExTick(1,1);});assert.match(await p.textContent('#ex-credit'),/₹1,000/);
  await p.click('#ex-go');await p.waitForTimeout(250);await suit(p,1495);await gen(p);
  const s=await st(p);assert.equal(s.inv.invoiceStatus,'Active');assert.deepEqual(s.stk[102],[4,0]);assert.deepEqual(s.stk[101],[0,1]);
  assert.equal(s.inv.costPrice,1400);assert.equal(s.inv.grandTotal,3345);assert.equal(s.cn[0].creditAmount,1000);
  assert.equal((await bill(p,'I85')).text,print0,'the old bill prints as before');
  const r=await J(p,()=>({c:_plCostOfSold([invoices[0]]).realIncl,pr:cpnBillProfit(invoices[0],0).paid,left:vcExLines(invoices[0]).filter(l=>!l.ret).map(l=>[l.qty,l.net]),line:vcBillCostInfo(invoices[0]).handTotal}));
  assert.equal(r.c,1400);assert.equal(r.pr,2345);assert.deepEqual(r.left,[[1,1295],[1,1000]]);assert.equal(r.line,false);
  // the rest comes back later: only the rest goes to stock, and now the bill is Returned
  await openEx(p);assert.match(await p.textContent('#ex-credit'),/₹2,295/);await p.click('#ex-later');await p.waitForTimeout(300);
  const t=await st(p);assert.equal(t.inv.invoiceStatus,'Returned');assert.deepEqual(t.stk[102],[5,0]);assert.deepEqual(t.stk[101],[1,0]);assert.equal(t.cn.length,2);
  const g=await J(p,()=>{const e=vcExFree;return creditNotes.reduce((a,c)=>a+c.creditAmount,0);});assert.equal(g,3295);
});
U('Nothing ticked is refused',null,async p=>{await openEx(p);await J(p,()=>vcExTick(0,0));await p.click('#ex-go');assert.ok(await J(p,()=>document.getElementById('vc-ex-modal').classList.contains('open')));});
U('Part-returned bill cancelled later: the returned piece is not put in stock twice',{invs:[TWO()],pays:[pay(REF,3345,'I85')]},async p=>{
  await openEx(p);await J(p,()=>vcExTick(1,0));await p.click('#ex-later');await p.waitForTimeout(300);
  await J(p,()=>_applyInvoiceStatus(invoices[0],'Cancelled'));const s=await st(p);assert.deepEqual(s.stk[101],[1,0]);assert.deepEqual(s.stk[102],[5,0]);
});

// ── 4. later, paid back, used again ──
U('Customer will choose later: credit waits, is offered on the next bill, and is used once',null,async p=>{
  await openEx(p);await p.click('#ex-later');await p.waitForTimeout(400);
  let s=await st(p);assert.equal(s.n,1);assert.equal(s.inv.invoiceStatus,'Returned');assert.equal(s.cn.length,1);
  const txt=()=>J(p,()=>{showPage('sales',document.getElementById('bnav-sales'));renderSales();return document.querySelector('.card[data-sid="I85"]').textContent;});
  assert.match(await txt(),/Credit ₹1,295 waiting/);
  await J(p,()=>{showPage('invoice',document.getElementById('bnav-invoice'));const e=document.getElementById('c-phone');e.value='+91 98765 00011';e.dispatchEvent(new Event('input',{bubbles:true}));document.getElementById('c-name').value='Test Customer';});
  await p.waitForTimeout(300);assert.match(await p.textContent('#vc-ex-card'),/₹1,295.*085/s);
  await p.click('#ex-use');await suit(p,1295);await gen(p);
  s=await st(p);assert.equal(s.cn.length,1,'the same credit note');assert.equal(s.last.exCnId,s.cn[0].id);
  assert.equal(await J(p,()=>vcExFree(creditNotes[0])),false);
  await J(p,()=>{resetInvoiceForm();const e=document.getElementById('c-phone');e.value='9876500011';e.dispatchEvent(new Event('input',{bubbles:true}));});await p.waitForTimeout(300);
  assert.equal(await J(p,()=>!!document.getElementById('ex-use')),false,'not offered twice');
});
U('Credit paid back in money: no longer offered; can be undone',null,async p=>{
  await openEx(p);await p.click('#ex-later');await p.waitForTimeout(400);
  await J(p,()=>vcExPaidBack(creditNotes[0].id));assert.equal(await J(p,()=>vcExFree(creditNotes[0])),false);
  await J(p,()=>vcExPaidBack(creditNotes[0].id));assert.equal(await J(p,()=>vcExFree(creditNotes[0])),true);
});
U('New bill cancelled: credit is free again and can be used; the cancelled bill cannot come back',null,async p=>{
  await full(p,1495);await J(p,()=>_applyInvoiceStatus(invoices[1],'Cancelled'));
  assert.equal(await J(p,()=>vcExFree(creditNotes[0])),true);
  await J(p,()=>vcExUse(creditNotes[0].id));await p.waitForTimeout(250);await suit(p,1295);await gen(p);
  const s=await st(p);assert.equal(s.n,3);assert.equal(s.cn.length,1);
  await J(p,()=>_applyInvoiceStatus(invoices[1],'Active'));assert.equal(await J(p,()=>invoices[1].invoiceStatus),'Cancelled');
});
U('The exchanged suit is exchanged again: the first credit does not come back a second time',{pays:[pay(REF,1345,'I85'),pay(REF2,200)]},async p=>{
  await openEx(p);await p.click('#ex-go');await p.waitForTimeout(250);await suit(p,1495);await J(p,r=>vcPayLinkHere('U:'+r),REF2);await gen(p);
  const id=await J(p,()=>invoices[1].id);await openEx(p,id);assert.match(await p.textContent('#ex-credit'),/₹1,495/);assert.equal(await p.$('#ex-recv'),null);
  await p.click('#ex-later');await p.waitForTimeout(400);
  assert.deepEqual(await J(p,()=>creditNotes.map(c=>vcExFree(c))),[false,true]);
});
U('Exchanged bill cannot be made active again',null,async p=>{await full(p,1295);await J(p,()=>_applyInvoiceStatus(invoices[0],'Active'));const s=await st(p);assert.equal(s.inv.invoiceStatus,'Returned');assert.deepEqual(s.stk[101],[1,0]);});
U('Credit note made by hand on a returned bill can be used',{invs:[OLD({invoiceStatus:'Returned'})],prods:[PROD(101,1,{qtySold:0,qtyOriginal:1}),PROD(102,3)],cns:[{id:'N4',cnNo:'CN/'+fy+'/004',cnDate:T0,fy,refInvId:'I85',refInvNo:'INV/'+fy+'/085',refInvDate:D8,custName:'Test Customer',custPhone:'9876500011',custState:'Punjab',reason:'Return',creditAmount:1295,isGST:true,gstReversed:62.5,taxableReversed:1232.5,notes:'',updatedAt:D8+'T05:00:00.000Z'}]},async p=>{
  await openEx(p);await p.click('#ex-go');await p.waitForTimeout(250);await suit(p,1495);await gen(p);
  const s=await st(p);assert.equal(s.cn.length,1);assert.equal(s.cn[0].gstReversed,62.5,'a note already made keeps its figures');assert.equal(s.last.exCnNo,'CN/'+fy+'/004');assert.equal(s.last.exCredit,1295);assert.deepEqual(s.stk[101],[1,0]);
});

// ── 5. books ──
U('Sales Book, GST pack: bill, credit note and new bill add up; HSN of the returned suit only',null,async p=>{
  await full(p,1495);
  const r=await J(p,ym=>{const e=vcSbEntries(),g=gpBuild({invoices,creditNotes,debitNotes},ym);return{cn:e.find(x=>x.type==='Credit Note'),rows:g.rows.length,h:g.hsn,notes:g.notes};},T0.slice(0,7));
  assert.equal(r.cn.tax18,0);assert.equal(r.cn.tax5,-1233.33);assert.equal(r.cn.total,-1295);
  assert.equal(r.notes.length,1);assert.equal(r.notes[0].value,-1295);
  const ship=r.h.find(x=>x.hsn==='9965');if(ship)assert.ok(ship.taxable>0,'shipping is not reversed');
});
U('P&L: old sale out, new sale in, nothing twice',null,async p=>{
  await full(p,1495);
  const t=await J(p,()=>{const d=document.createElement('div');const h=renderPLContent(invoices,[],{era:'all',cutoff:'',from:'',to:''});d.innerHTML=typeof h==='string'?h:document.getElementById('pl-content')?.innerHTML||'';return{t:d.textContent.replace(/\s+/g,' '),c:_plCostOfSold(invoices.filter(i=>!isVoidInvoice(i))).realIncl};});
  assert.equal(t.c,900);if(t.t)assert.doesNotMatch(t.t,/2,840/);
});
U('Cash paid for the old suit stays counted as received after the exchange; paid back: it stops',{pays:[],invs:[OLD({payRefs:'',payCash:1345})],seed:{}},async p=>{
  await J(p,()=>{vcxStore('payr',{id:'UM1',utr:'M1765350000000123',amount:1345,mode:'cash',src:'manual',invId:'I85',invNo:'x',claimId:'',notSale:false,at:'2026-12-10T12:00:00+05:30'});});
  await openEx(p);assert.equal(await p.$('#ex-recv'),null);await p.click('#ex-later');await p.waitForTimeout(400);
  const ns=()=>J(p,()=>vcPayViewNow().payments.find(x=>x.mode==='cash').notSale);
  assert.equal(await ns(),false);await J(p,()=>vcExPaidBack(creditNotes[0].id));assert.equal(await ns(),true);
});
U('Coupon: no second coupon for the exchange; a first one still comes when the old bill earned none',null,async p=>{
  const r=await J(p,()=>{const cfg={on:true,start:'2026-01-01'},o={id:'A',isGST:true,invoiceStatus:'Returned',invDate:'2026-12-01',grandTotal:1600},n={id:'B',isGST:true,invDate:'2026-12-10',grandTotal:1700,exInvId:'A',exCnId:'N'};
    const f=c=>cpnScan([o,n],c,cfg,()=>true,null,0).map(x=>[x.invId,x.amount,x.status]);return[f([{id:'CA',invId:'A',amount:50,status:'active',code:'VC-50-ABCD'}]),f([]),f([{id:'CA',invId:'A',amount:0,status:'none'}])];});
  assert.deepEqual(r[0],[['B',0,'none']]);assert.deepEqual(r[1],[['B',50,'offered']]);assert.deepEqual(r[2],[['B',50,'offered']]);
});
U('Dropship suit: no stock moves, it is under Returned in the Dropship Report, also in a part return',{invs:[TWO({itemsArr:[line({prodNo:101}),line({prodNo:102,desc:'Suit B',unitPrice:1000,costPrice:600,qty:2,dsSupId:'S1',dsSupName:'Sup',dsDate:D8})]})],pays:[pay(REF,3345,'I85')],seed:{vc_sup:[{id:'S1',name:'Sup'}]}},async p=>{
  await openEx(p);await J(p,()=>{vcExTick(0,0);vcExTick(1,1);});await p.click('#ex-later');await p.waitForTimeout(400);
  const s=await st(p);assert.deepEqual(s.stk[102],[3,1]);assert.equal(s.inv.invoiceStatus,'Active');
  const r=await J(p,()=>_dsRows(false).map(x=>[x.qty,x.isVoid]));assert.deepEqual(r.sort(),[[1,false],[1,true]]);
});
U('COD label asks for the difference only; walk-in QR is for the difference; settled bill needs no QR',null,async p=>{
  const r=await J(p,()=>{const i={payMode:'COD',grandTotal:1495,exCnId:'N',exCredit:1295},s={...i,exCredit:1500};openUpiQrModal(i);const q=document.getElementById('upi-qr-amount').value;closeUpiQrModal();return[payLine(i,1495),payLine(s,1495),payLine({payMode:'COD',grandTotal:1495},1495),q];});
  assert.match(r[0],/collect ₹200\.00/);assert.equal(r[1],'Prepaid');assert.match(r[2],/₹1,495\.00/);assert.equal(r[3],'200.00');
});
U('Bill of Supply (no GST): credit note has no tax',{invs:[OLD({isGST:false,invNo:'INV-085'})]},async p=>{await openEx(p);await p.click('#ex-later');await p.waitForTimeout(300);const s=await st(p);assert.equal(s.cn[0].gstReversed,0);assert.equal(s.cn[0].cnNo,'CN-001');
  await J(p,()=>{showPage('sales',document.getElementById('bnav-sales'));renderSales();deleteInvoiceByIdx(salesFiltered.findIndex(i=>i.id==='I85'));});assert.equal((await st(p)).n,1);assert.equal(await J(p,()=>document.getElementById('confirm-modal').classList.contains('open')),false,'an exchanged bill is not deleted');});

// ── 6. screen, tabs, sync, take payment ──
U('Menu has Exchange on an active bill; Remove exchange leaves everything as it was',null,async p=>{
  await J(p,()=>{showPage('sales',document.getElementById('bnav-sales'));renderSales();uiInvMenu(0,document.querySelector('.ui-morebtn'));});
  await p.locator('.ui-sheet-item',{hasText:'Exchange'}).click();await p.waitForTimeout(150);assert.ok(await p.$('#vc-ex-modal.open'));
  await p.click('#ex-go');await p.waitForTimeout(250);await suit(p,1495);await p.click('#ex-remove');await p.waitForTimeout(150);
  assert.equal(await J(p,()=>_vcEx),null);await gen(p);const s=await st(p);assert.equal(s.cn.length,0);assert.equal(s.inv.invoiceStatus,'Active');assert.ok(!s.last.exCnId);assert.equal((await bill(p)).ex,'');
});
U('The exchange stays with its customer tab, and after a reload',null,async p=>{
  await openEx(p);await p.click('#ex-go');await p.waitForTimeout(250);await suit(p,1495);
  await J(p,()=>{vcTabSaveNow();vcTabNew();});assert.equal(await J(p,()=>_vcEx),null);
  await J(p,()=>vcTabSwitch(_vcTabs[0].id));assert.equal(await J(p,()=>_vcEx&&_vcEx.oldId),'I85');
  await J(p,()=>{vcTabSaveNow();vcTabsReset();});assert.equal(await J(p,()=>_vcEx&&_vcEx.oldId),'I85');
});
U('Make QR: Take payment opens with the difference; the paid sale goes to the same bill',null,async p=>{
  await openEx(p);await p.click('#ex-go');await p.waitForTimeout(250);await suit(p,1495);await p.click('#ex-qr');await p.waitForTimeout(200);
  assert.equal(await p.inputValue('#vc-take-price'),'200');assert.match(await p.inputValue('#vc-take-phone'),/98765/);
  await p.click('#vc-take-make');await p.waitForFunction(()=>payClaims.length===1);
  await J(p,()=>{vcPayCloseTake();const c=payClaims[0];bankAlerts.push({id:'633900000009',utr:'633900000009',amount:c.amount,txnAt:new Date().toISOString(),src:'sms'});_paySetRec('633900000009',{claimId:c.id});showPage('dash',document.getElementById('bnav-dash'));vcPayStartBill('C:'+c.id);});await p.waitForTimeout(300);
  const r=await J(p,()=>({ex:_vcEx&&_vcEx.oldId,l:!!_vcPayLink,tabs:_vcTabs.length}));assert.deepEqual(r,{ex:'I85',l:true,tabs:1});
  assert.deepEqual(await gen(p),[]);assert.equal((await st(p)).inv.invoiceStatus,'Returned');
});
U('Old bill exchanged or cancelled on the other phone while the form was open: stopped, nothing saved',null,async p=>{
  await openEx(p);await p.click('#ex-go');await p.waitForTimeout(250);await suit(p,1495);
  p.be.sheets.CreditNotes=[{id:'OTHER',cnNo:'CN/'+fy+'/001',cnDate:T0,fy,refInvId:'I85',refInvNo:'x',custName:'T',creditAmount:1295,exch:true,exCredit:1295,reason:'Return',isGST:true,gstReversed:61.67,updatedAt:new Date().toISOString()}];
  await gen(p);const s=await st(p);assert.equal(s.n,1);assert.equal(s.cn.length,1);
});
U('Declining the question saves nothing',null,async p=>{await openEx(p);await p.click('#ex-go');await p.waitForTimeout(250);await suit(p,1495);await gen(p,['n']);const s=await st(p);assert.equal(s.n,1);assert.equal(s.cn.length,0);assert.equal(s.inv.invoiceStatus,'Active');assert.deepEqual(s.stk[101],[0,1]);});
U('Sheet round trip: text values from the sheet give the same bill',null,async p=>{
  await full(p,1495);const a=(await bill(p)).ex;
  const b=await J(p,()=>{const r=flattenInvoice(invoices[1]);Object.keys(r).forEach(k=>{r[k]=r[k]==null?'':String(r[k]);});r.exInvDate=new Date(r.exInvDate+'T00:00:00').toString();const i=parseInvoiceRow(r);const d=document.createElement('div');d.innerHTML=getInvHtml(i);const l=_mergeNewerInvoice({id:r.id,itemsArr:[]},r);const e=document.createElement('div');e.innerHTML=getInvHtml(l);return[d,e].map(x=>x.querySelector('[data-ex]').textContent.replace(/\s+/g,' '));});
  assert.deepEqual(b,[a,a]);
});
U('Same number bought again: stock comes back first, then goes out',null,async p=>{
  await openEx(p);await p.click('#ex-go');await p.waitForTimeout(250);await suit(p,1295,{prodNo:101});await gen(p);const s=await st(p);assert.deepEqual(s.stk[101],[0,1]);
});
U('Security: names and numbers with code in them stay text',{invs:[OLD({custName:'<img src=x onerror=window.__x=1>',invNo:'"><svg onload=window.__x=1>',itemsArr:[line({prodNo:101,desc:'<img src=x onerror=window.__x=1>'})]})]},async p=>{
  await openEx(p);await p.waitForTimeout(200);await p.click('#ex-go');await p.waitForTimeout(250);await suit(p,1495);await gen(p);
  await J(p,()=>{showPage('sales',document.getElementById('bnav-sales'));renderSales();document.body.insertAdjacentHTML('beforeend','<div id=zz>'+getInvHtml(invoices[1])+'</div>');});await p.waitForTimeout(300);
  assert.equal(await J(p,()=>window.__x),undefined);assert.equal(await p.$$eval('#zz [data-ex] svg,#zz [data-ex] img',x=>x.length),0);
});
U('Damaged data never stops the pages; fits 320 px',{cns:[{id:'Z',cnNo:'',refInvId:'none',exch:'true',exCredit:'abc',exLines:'{bad',exShip:'x',isGST:'true',creditAmount:'',cnDate:''}]},async p=>{
  await J(p,()=>{invoices.push({id:'B',invNo:'INV/x/1',invDate:'2026-12-01',custName:'B',grandTotal:'100',itemsArr:'[]',exCnId:'nope',exCredit:'-5',invoiceStatus:'Active'});showPage('sales',document.getElementById('bnav-sales'));renderSales();renderDashboard();gpBuild({invoices,creditNotes,debitNotes},'2026-12');vcSbEntries();vcExOpen(invoices.find(i=>i.id==='B'));});
  await p.setViewportSize({width:320,height:640});await J(p,()=>vcExOpen(invoices.find(i=>i.id==='I85')));await p.waitForTimeout(200);
  assert.ok(await J(p,()=>document.documentElement.scrollWidth<=innerWidth+1&&document.querySelector('#vc-ex-modal .modal').scrollWidth<=document.querySelector('#vc-ex-modal .modal').clientWidth+1));
});

// ── 7. more edges ──
U('Any bill, any order of part returns: the credits add up to exactly what was paid for the suits',null,async p=>{
  const bad=await J(p,()=>{let sd=7;const R=n=>{sd=(sd*1103515245+12345)%2147483648;return sd%n;};const out=[];const keep=creditNotes.slice();
    for(let k=0;k<150;k++){
      const its=[];for(let i=0,n=1+R(4);i<n;i++)its.push({prodNo:'',desc:'S'+i,hsn:'511211',qty:1+R(3),unitPrice:500+R(2000)+R(100)/100,costPrice:R(900),discType:R(2)?'rs':'pct',discVal:R(3)?'':R(40),spill:[]});
      const suits=its.reduce((s,i)=>s+i.qty*i.unitPrice-itemDisc(i),0),ship=R(2)*50,off=R(2)*R(300)+R(100)/100,grand=vcMoney(suits-off+ship);
      const inv={id:'FZ'+k,invNo:'INV/x/'+k,invDate:'2026-12-01',isGST:true,custState:'Punjab',grandTotal:grand,shipping:ship,discount:0,costPrice:its.reduce((s,i)=>s+i.qty*i.costPrice,0),itemsArr:its,invoiceStatus:'Active',payRefs:''};
      invoices.push(inv);creditNotes=[];let sum=0,g=0;
      for(let t=0;t<20&&inv.invoiceStatus==='Active';t++){
        const L=vcExLines(inv).filter(l=>!l.ret),lines={},x=L[R(L.length)];lines[x.ix]=1+R(x.qty);
        const sel={lines,ship:false,recv:grand,cnId:''},c=vcExCalc(inv,sel);
        if(!(c.credit>0)||Math.abs(c.credit-c.amt)>0.005)out.push([k,'credit',c.credit,c.amt]);
        if(Math.abs(c.lines.reduce((s,l)=>s+l.v,0)-c.suits)>0.05)out.push([k,'lines']);
        vcExReturn({ex:{oldId:inv.id,invNo:'',invDate:'',credit:c.credit},c,restore:true});sum=vcMoney(sum+c.amt);
      }
      g=creditNotes.reduce((s,c)=>s+c.gstReversed,0);
      if(Math.abs(sum-vcMoney(grand-ship))>0.005)out.push([k,'sum',sum,grand-ship]);
      if(Math.abs(g-gstSplit(grand,ship,0).suitGST)>0.05)out.push([k,'gst',g]);
      if(new Set(creditNotes.map(c=>c.cnNo)).size!==creditNotes.length)out.push([k,'number twice']);
    }
    creditNotes=keep;return out;});
  assert.deepEqual(bad,[]);
});
U('Two taps on Generate, two taps on "choose later": one bill, one credit note',{invs:[TWO()],pays:[pay(REF,3345,'I85')]},async p=>{
  await openEx(p);await J(p,()=>{vcExTick(0,0);vcExTick(1,1);});await p.click('#ex-go');await p.waitForTimeout(250);await suit(p,1000);
  await J(p,()=>Promise.all([generateInvoice(),generateInvoice()]));await p.waitForTimeout(300);
  let s=await st(p);assert.equal(s.n,2);assert.equal(s.cn.length,1);assert.deepEqual(s.stk[102],[4,0]);
  await openEx(p);await J(p,()=>{vcExTick(0,0);vcExTick(1,1);return Promise.all([vcExLater(),vcExLater()]);});await p.waitForTimeout(300);
  s=await st(p);assert.equal(s.cn.length,2);assert.deepEqual(s.stk[102],[5,0]);
});
U('Buyer with a GSTIN (full layout) shows the exchange; bill total and tax stay whole',{invs:[OLD({custGstin:'03AAAAA0000A1Z5'})]},async p=>{
  await full(p,1495);const b=await bill(p);assert.match(b.text,/Grand Total.*1,495/);assert.match(b.ex,/Difference to pay.*₹200\.00/);assert.match(b.text,/GST Summary/);
});
U('Bill older than the stock count: asks if the suit came back; No leaves the count',{prods:[PROD(101,0,{stockCountDate:day(-2)}),PROD(102,3)]},async p=>{
  await openEx(p);await p.click('#ex-go');await p.waitForTimeout(250);await suit(p,1295);const a=await gen(p,['n']);
  assert.equal(a.length,1);assert.match(a[0],/stock/i);const s=await st(p);assert.equal(s.n,2);assert.deepEqual(s.stk[101][0],0);assert.equal(s.inv.invoiceStatus,'Returned');
});
U('No internet to the sheet: asks before making the credit note; No saves nothing',null,async p=>{
  p.be.opts.failReadSheets=new Set(['CreditNotes']);await openEx(p);await p.click('#ex-go');await p.waitForTimeout(250);await suit(p,1295);
  const a=await gen(p,['n']);assert.match(a[0],/other phone/);const s=await st(p);assert.equal(s.n,1);assert.equal(s.cn.length,0);
});
U('A date set by hand before the credit note is refused; the next number is taken from the notes',{cns:[{id:'N7',cnNo:'CN/'+fy+'/007',cnDate:D8,fy:'2026-07-01T00:00:00.000Z',refInvId:'zz',creditAmount:10,isGST:true,gstReversed:0.5,reason:'Return',updatedAt:D8+'T05:00:00.000Z'}]},async p=>{
  await openEx(p);await p.click('#ex-go');await p.waitForTimeout(250);await suit(p,1295);
  await J(p,d=>{_vcDateHand=true;document.getElementById('inv-date').value=d;},day(-3));await gen(p);assert.equal((await st(p)).n,1);
  await J(p,d=>{document.getElementById('inv-date').value=d;},T0);await gen(p);const s=await st(p);assert.equal(s.n,2);assert.equal(s.last.exCnNo,'CN/'+fy+'/008');
});
U('Bill already marked Returned without a credit note: Exchange makes the note, stock is not touched again',{invs:[OLD({invoiceStatus:'Returned'})],prods:[PROD(101,1,{qtySold:0,qtyOriginal:1}),PROD(102,3)]},async p=>{
  await openEx(p);await p.click('#ex-go');await p.waitForTimeout(250);await suit(p,1495);await gen(p);const s=await st(p);assert.equal(s.cn[0].creditAmount,1295);assert.deepEqual(s.stk[101],[1,0]);assert.equal(s.last.exCredit,1295);
});
U('Payment for the difference added later: the bill changes to paid, and back when removed',null,async p=>{
  await full(p,1495);const id=await J(p,()=>invoices[1].id);
  assert.equal(await J(p,()=>_payOpenBills(vcPayViewNow()).length),1,'on the Payments page as part paid');
  await J(p,id=>{vcPayAddPart('I:'+id);document.getElementById('vc-part-amt').value='200';vcPayAddPartSave();},id);
  assert.match((await bill(p)).ex,/Difference paid in cash ?₹200/);assert.equal(await J(p,()=>_payOpenBills(vcPayViewNow()).length),0);
  await J(p,()=>vcPayRemovePart(payRecs.find(r=>/^M\d/.test(r.utr)).utr));assert.match((await bill(p)).ex,/Difference to pay ?₹200/);
});
(async()=>{let bad=0;const only=process.argv[2];for(const t of tests){if(only&&!only.split('|').some(x=>t.n.includes(x)))continue;try{await t.f();console.log('PASS',t.n);}catch(e){bad++;console.log('FAIL',t.n,'\n  ',String(e.stack||e).split('\n').slice(0,9).join('\n   '));}}console.log(bad?bad+' failed':'all passed',tests.length);process.exit(bad?1:0);})();
