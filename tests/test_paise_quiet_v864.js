// v15.64.0: a gap under ₹1 between payment and bill is not asked about; a QR paid a second time is mentioned on the bill form.
// Made-up data only.
const {makeBackend,openApp,waitIdle}=require('./harness');
const assert=require('assert');
const NOW=Date.now(),ago=h=>new Date(NOW-h*3600e3).toISOString();
const A='633912345678',B='633912345679';
const claim=(x={})=>Object.assign({id:'C1',price:945,amount:944.95,status:'open',createdAt:ago(20),invId:'I1',invNo:'INV/2026-27/901'},x);
const alert=(u,amount,h)=>({id:'U'+u,utr:u,amount,txnAt:ago(h),payer:'X',src:'sms'});
const recA={id:'U'+A,utr:A,claimId:'C1',invId:'I1',invNo:'INV/2026-27/901'};
// yesterday's QR is billed, and the same amount came in again today
const again=()=>({claims:[claim()],recs:[recA],alerts:[alert(A,944.95,19),alert(B,944.95,1)]});
const one=(amount,claims=[])=>()=>({claims,recs:[],alerts:[alert(B,amount,1)]});
const tests=[];
function P(n,data,fn,vp){tests.push({n,f:async()=>{
  const d=data(),be=makeBackend();be.sheets.PayClaims=d.claims;be.sheets.PayRecs=d.recs;be.sheets.BankAlerts=d.alerts;
  const p=await openApp(be,{vc_pay_claims:d.claims,vc_pay_recs:d.recs,vc_bank_alerts:d.alerts,vc_s:{address:'Addr 1',phone:'9999999999',bizName:'Test Biz',upiId:'x@upi',upiName:'Test',gstin:'03ABCDE1234F1Z5',gstEnabled:true}});
  try{if(vp)await p.setViewportSize(vp);await p.waitForTimeout(1200);await waitIdle(p,60000);await p.evaluate(()=>vcPayPull(true));await p.waitForTimeout(300);await fn(p);assert.deepEqual(p.errors,[]);}finally{await p.close2();}
}});}
async function bill(p,key,price=945,mode='walk'){
  await p.evaluate(([key,price,mode])=>{showPage('invoice',document.getElementById('bnav-invoice'));vcFormMode(mode);
    items=[{id:1,prodNo:'',desc:'Unstitched Suit',hsn:'540754',qty:1,unitPrice:price,discType:'rs',discVal:''}];itemId=1;renderItems();
    document.getElementById('c-state').value='Punjab';document.getElementById('shipping').value='0';vcPayLinkHere(key);recalc();},[key,price,mode]);
  await p.waitForTimeout(200);
}
const gen=async p=>{await p.evaluate(()=>{window.__g=undefined;generateInvoice().then(()=>window.__g=1);});await p.waitForTimeout(1200);};
const asked=p=>p.evaluate(()=>document.getElementById('confirm-modal').classList.contains('open')?document.getElementById('confirm-modal').innerText:'');
const last=p=>p.evaluate(()=>{const i=invoices[invoices.length-1];return i?{gt:i.grandTotal,adj:i.qrAdj,refs:i.payRefs}:null;});
const sum=p=>p.innerText('#summary-box'),card=p=>p.innerText('#vc-paylink-card');

P('Rule: under ₹1 is quiet, ₹1 to ₹10 asks, the QR\'s own paise never ask, over ₹10 is short',one(10),async p=>{
  const r=await p.evaluate(()=>[[945,944.95,0],[945,944.01,0],[945,944,0],[945,943.5,0],[945,942,3],[945,941,3],[945,935,0],[945,934.99,0],[945,945,0],[945,945.05,0],[945,NaN,0],['945','944.95',null]].map(a=>{const x=payBillAdj(...a);return x.kind+(x.kind==='adjust'?':'+x.adj+(x.ask?':ask':''):'');}));
  assert.deepEqual(r,['adjust:0.05','adjust:0.99','adjust:1:ask','adjust:1.5:ask','adjust:3','adjust:4:ask','adjust:10:ask','short','exact','over','short','adjust:0.05']);
});
P('Same QR paid again: bill is made without a question, equals the money received, reference kept',again,async p=>{
  await bill(p,'U:'+B);assert.doesNotMatch(await sum(p),/you will be asked/);assert.match(await sum(p),/UPI payment adjustment/);
  await gen(p);assert.equal(await asked(p),'');const i=await last(p);assert.equal(i.gt,944.95);assert.equal(i.adj,0.05);assert.equal(String(i.refs),B);
});
P('Same QR paid again: the form says so, with the date and bill number',again,async p=>{
  await bill(p,'U:'+B);const d=await p.evaluate(t=>fmtDate(_payDay(t)),ago(19));const t=await card(p);
  assert.match(t,/Same QR was already paid/);assert.ok(t.includes(d),t);assert.ok(t.includes('INV/2026-27/901'),t);
  await p.evaluate(()=>vcPayUnlinkBill());assert.doesNotMatch(await card(p),/Same QR/);
});
P('Same QR paid twice before the first is billed: said too, without a bill number',()=>({claims:[claim({invId:'',invNo:''})],recs:[{id:'U'+A,utr:A,claimId:'C1'}],alerts:[alert(A,944.95,19),alert(B,944.95,1)]}),async p=>{
  await bill(p,'U:'+B);const t=await card(p);assert.match(t,/Same QR was already paid/);assert.doesNotMatch(t,/bill\s*[),]|undefined|null/);
  await bill(p,'C:C1');assert.doesNotMatch(await card(p),/Same QR/);
});
P('First payment of a QR: no note, no question',()=>({claims:[claim({invId:'',invNo:''})],recs:[],alerts:[alert(A,944.95,1)]}),async p=>{
  await bill(p,'C:C1');assert.doesNotMatch(await card(p),/Same QR/);await gen(p);assert.equal(await asked(p),'');assert.equal((await last(p)).gt,944.95);
});
P('No note for: another amount, a QR made after the payment, a payment added by hand, a cancelled unpaid QR',()=>({
  claims:[claim(),claim({id:'C2',price:800,amount:799.9,createdAt:ago(.2),paidMark:'bank',paidAt:ago(.1),invId:'I2'}),claim({id:'C3',price:700,amount:700,added:true,paidMark:'bank',invId:'I3'}),claim({id:'C4',price:600,amount:599.9,status:'cancelled',invId:'',invNo:''})],
  recs:[recA],alerts:[alert(A,944.95,19),alert('633912345601',944.96,1),alert('633912345602',799.9,1),alert('633912345603',700,1),alert('633912345604',599.9,1)]}),async p=>{
  for(const u of ['01','02','03','04']){await bill(p,'U:6339123456'+u);const t=await card(p);assert.match(t,/Ref 6339123456/);assert.doesNotMatch(t,/Same QR/,u);}
});
P('₹5 less, no QR behind it: still asks; Cancel makes no bill, OK makes it',one(940),async p=>{
  await bill(p,'U:'+B);assert.match(await sum(p),/you will be asked/);const n=await p.evaluate(()=>invoices.length);
  await gen(p);assert.match(await asked(p),/Payment is less than the bill/);assert.doesNotMatch(await asked(p),/QR/);
  await p.click('#confirm-modal button:has-text("Cancel")');await p.waitForTimeout(400);assert.equal(await p.evaluate(()=>invoices.length),n);
  await gen(p);await p.click('#confirm-modal button:has-text("OK")');await p.waitForTimeout(900);assert.equal((await last(p)).gt,940);
});
P('Old QR paid again for a dearer bill (₹5 more): still asks',again,async p=>{await bill(p,'U:'+B,949.95);await gen(p);assert.match(await asked(p),/Payment is less than the bill/);});
P('Paid more, and more than ₹10 less: still ask',again,async p=>{
  await bill(p,'U:'+B,944);await gen(p);assert.match(await asked(p),/Paid more/);await p.click('#confirm-modal button:has-text("Cancel")');await p.waitForTimeout(300);
  await bill(p,'U:'+B,1000);await gen(p);assert.match(await asked(p),/Bill is more than the payment/);
});
P('Security: code in a bill number or date never runs in the note',()=>{const d=again(),x='<img src=x onerror=window.__x=1>';d.claims[0].invNo=x;d.recs[0].invNo=x;d.claims[0].paidAt=x;d.alerts[0].payer=x;return d;},async p=>{
  await bill(p,'U:'+B);await p.waitForTimeout(300);assert.match(await card(p),/Same QR/);assert.equal(await p.evaluate(()=>window.__x),undefined);assert.equal(await p.locator('#vc-paylink-card img').count(),0);
});
for(const vp of [{width:320,height:640},{width:390,height:844},{width:1280,height:800}])P('Layout '+vp.width+'px: the note is visible and fits (Online bill)',again,async p=>{
  await bill(p,'U:'+B,945,'online');const n=p.locator('#vc-pay-again');await n.scrollIntoViewIfNeeded();const b=await n.boundingBox();
  assert.ok(b&&b.x>=0&&b.x+b.width<=vp.width,JSON.stringify(b));assert.ok(await p.evaluate(()=>document.documentElement.scrollWidth<=innerWidth+1));
  if(process.env.SHOT)await p.screenshot({path:process.env.SHOT+vp.width+'.png'});
},vp);
(async()=>{let pass=0,fail=0;
  for(const t of tests){try{await t.f();pass++;console.log('PASS',t.n);}catch(e){fail++;console.log('FAIL',t.n,'\n   ',e.message.split('\n').slice(0,8).join(' '));}}
  console.log(`\n${pass} passed, ${fail} failed`);process.exit(fail?1:0);})();
