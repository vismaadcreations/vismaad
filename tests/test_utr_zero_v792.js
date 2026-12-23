// v14.92.0: a UPI reference that starts with 0 (012345678901) loses the 0 in Google Sheets (kept as the number
// 12345678901). The app must read the full reference back from the row id (U + reference) and still match the sale.
const {makeBackend,openApp,waitIdle}=require('./harness');
const assert=require('assert');
const NOW=Date.now(),iso=ms=>new Date(ms).toISOString();
const UTR='012345678901',CUT='12345678901';
const CLAIM={id:'C1797300000000000833',price:2345,amount:2344.92,createdAt:iso(NOW-18*3600e3),status:'open',updatedAt:iso(NOW-18*3600e3),phone:'+91 90000 00045'};
const ALERT_SHEET={id:'U'+UTR,utr:CUT,amount:'2344.92',acct:'1045',payer:'SAMPLE PAYER',date:'2026-12-16',txnAt:iso(NOW-60e3),recAt:iso(NOW-50e3),src:'sms'};
// dated 5 minutes ago: a fixed date stopped matching the sale (made 18 h ago) once it was days old
const IST=new Date(NOW-3e5+330*60e3).toISOString(),SMSDT=IST.slice(8,10)+'-'+IST.slice(5,7)+'-'+IST.slice(2,4)+', '+IST.slice(11,19);
const SMS='INR 2344.92 credited\nA/c no. XX1045\n'+SMSDT+' IST\nUPI/P2A/012345678901/SAMPLE PAYER/BARB/Paym - Axis Bank';
const tests=[];const T=(n,f)=>tests.push({n,f});
async function start(sheets,seed,vp){
  const be=makeBackend();
  be.sheets.PayClaims=(sheets.claims||[]).map(x=>Object.assign({},x));
  be.sheets.PayRecs=(sheets.recs||[]).map(x=>Object.assign({},x));
  be.sheets.BankAlerts=(sheets.alerts||[]).map(x=>Object.assign({},x));
  const page=await openApp(be,Object.assign({vc_s:{address:'Addr 1',phone:'9999999999',bizName:'Test Biz',upiId:'x@upi',upiName:'Test'}},seed||{}));
  if(vp)await page.setViewportSize(vp);
  await page.waitForTimeout(1500);await waitIdle(page,60000);
  await page.evaluate(()=>vcPayPull(true));await page.waitForTimeout(400);
  return {be,page};
}
const linked=(p,utr)=>p.evaluate(u=>{const r=payRecs.find(x=>String(x.id)==='U'+u);return r?{utr:String(r.utr),claimId:r.claimId||''}:null;},utr);

// ── unit: payUtrFix ──
T('Unit: payUtrFix gives back the lost first 0, and leaves every other row alone',async()=>{
  const {page}=await start({},{});
  try{
    const r=await page.evaluate(()=>{const f=payUtrFix;return{
      lost:f({id:'U012345678901',utr:'12345678901'}).utr,
      num:f({id:'U012345678901',utr:12345678901}).utr,
      twoZeros:f({id:'U001234567890',utr:'1234567890'}).utr,
      dotZero:f({id:'U012345678901',utr:'12345678901.0'}).utr,
      ok:f({id:'U634400000229',utr:'634400000229'}).utr,
      otherId:f({id:'U112345678901',utr:'12345678901'}).utr,
      noId:f({utr:'12345678901'}).utr,
      plainId:f({id:'12345678901',utr:'12345678901'}).utr,
      manual:f({id:'UM1796800000000785',utr:'M1796800000000785'}).utr,
      blank:f({id:'U012345678901',utr:''}).utr,
      junk:f({id:'U012345678901',utr:'1234567890x'}).utr,
      sameObj:(()=>{const o={id:'U634400000229',utr:'634400000229'};return f(o)===o;})(),
      keepsRest:JSON.stringify(f({id:'U012345678901',utr:'12345678901',amount:2344.92,claimId:'C1'})),
      bad:[f(null),f(undefined),f('x')].map(String).join('|')
    };});
    assert.equal(r.lost,'012345678901');assert.equal(r.num,'012345678901');assert.equal(r.twoZeros,'001234567890');assert.equal(r.dotZero,'012345678901');
    assert.equal(r.ok,'634400000229');assert.equal(r.otherId,'12345678901','id that does not end in the same digits is not changed');
    assert.equal(r.noId,'12345678901');assert.equal(r.plainId,'12345678901');assert.equal(r.manual,'M1796800000000785');
    assert.equal(r.blank,'');assert.equal(r.junk,'1234567890x');assert.equal(r.sameObj,true);
    assert.deepEqual(JSON.parse(r.keepsRest),{id:'U012345678901',utr:'012345678901',amount:2344.92,claimId:'C1'});
    assert.equal(r.bad,'null|undefined|x');
  }finally{await page.close2();}
});

T('Unit: vcxNorm fixes BankAlerts and PayRecs rows only',async()=>{
  const {page}=await start({},{});
  try{
    const r=await page.evaluate(()=>({bank:vcxNorm('bank',{id:'U012345678901',utr:'12345678901',amount:'2344.92'}),
      payr:vcxNorm('payr',{id:'U012345678901',utr:'12345678901',claimId:'C1'}).utr,
      payc:vcxNorm('payc',{id:'U012345678901',utr:'12345678901',price:'1',amount:'1'}).utr}));
    assert.equal(r.bank.utr,'012345678901');assert.equal(r.bank.amount,2344.92);assert.equal(r.payr,'012345678901');assert.equal(r.payc,'12345678901');
  }finally{await page.close2();}
});

// ── integration ──
T('The real case: sheet has 12345678901, waiting ₹2,344.92 sale gets matched to 012345678901',async()=>{
  const {page,be}=await start({claims:[CLAIM],alerts:[ALERT_SHEET]},{});
  try{
    const l=await linked(page,UTR);
    assert.ok(l,'a payment record was made');assert.equal(l.utr,UTR);assert.equal(l.claimId,CLAIM.id);
    const v=await page.evaluate(()=>{const v=vcPayViewNow();return{waiting:v.waiting.map(x=>x.claim&&String(x.claim.id))};});
    assert.ok(!v.waiting.includes(CLAIM.id),'no longer waiting for bank');
    await page.waitForTimeout(800);
    const w=(be.sheets.PayRecs||[]).find(x=>x.id==='U'+UTR);assert.ok(w&&w.claimId===CLAIM.id,'link saved to the sheet');
    assert.deepEqual(page.errors,[]);
  }finally{await page.close2();}
});

T('Phone already holding the broken row (saved before the fix) is fixed on start and matches',async()=>{
  const {page}=await start({claims:[CLAIM],alerts:[]},{vc_pay_claims:[CLAIM],vc_bank_alerts:[Object.assign({},ALERT_SHEET,{amount:2344.92})]});
  try{
    const u=await page.evaluate(()=>bankAlerts.map(a=>String(a.utr)));assert.deepEqual(u,[UTR]);
    const l=await linked(page,UTR);assert.ok(l&&l.claimId===CLAIM.id);
  }finally{await page.close2();}
});

T('A sheet PayRecs row with the lost 0 still counts (sale shown as paid, no double match)',async()=>{
  const rec={id:'U'+UTR,utr:CUT,claimId:CLAIM.id,updatedAt:iso(NOW-30e3)};
  const {page}=await start({claims:[CLAIM],alerts:[ALERT_SHEET],recs:[rec]},{});
  try{
    const r=await page.evaluate(()=>({n:payRecs.length,utrs:payRecs.map(x=>String(x.utr)),links:payMatch(bankAlerts,payRecs,payClaims).length}));
    assert.equal(r.n,1);assert.deepEqual(r.utrs,[UTR]);assert.equal(r.links,0);
  }finally{await page.close2();}
});

T('Pasting the same SMS again says it is already in the list (no second copy)',async()=>{
  const {page}=await start({claims:[CLAIM],alerts:[ALERT_SHEET]},{});
  try{
    const r=await page.evaluate(async s=>{const ok=await vcPayPasteText(s);return{ok,n:bankAlerts.length};},SMS);
    assert.equal(r.ok,true);assert.equal(r.n,1);
  }finally{await page.close2();}
});

T('Pasting the SMS on a phone that never got it: matched, reference kept with its 0',async()=>{
  const {page}=await start({claims:[CLAIM],alerts:[]},{});
  try{
    await page.evaluate(async s=>{await vcPayPasteText(s);},SMS);await page.waitForTimeout(300);
    const l=await linked(page,UTR);assert.ok(l&&l.utr===UTR&&l.claimId===CLAIM.id);
  }finally{await page.close2();}
});

T('Normal references (no leading 0) still match as before',async()=>{
  const c=Object.assign({},CLAIM,{id:'C2',price:1100,amount:1099.9});
  const a={id:'U321300000141',utr:'321300000141',amount:'1099.9',txnAt:iso(NOW-60e3),src:'sms'};
  const {page}=await start({claims:[c],alerts:[a]},{});
  try{const l=await linked(page,'321300000141');assert.ok(l&&l.claimId==='C2');}finally{await page.close2();}
});

T('Payments page shows the payment as matched on laptop and phone widths, no errors',async()=>{
  for(const vp of [{width:1280,height:800},{width:390,height:844}]){
    const {page}=await start({claims:[CLAIM],alerts:[ALERT_SHEET]},{},vp);
    try{
      await page.evaluate(()=>showSubPage('payments'));await page.waitForTimeout(500);
      const t=await page.evaluate(()=>{const el=document.getElementById('subpage-payments')||document.body;return el.innerText;});
      assert.ok(t.includes('012345678901')||t.includes('2,344.92'),'payment visible');
      const over=await page.evaluate(()=>document.documentElement.scrollWidth>window.innerWidth+1);assert.equal(over,false,'no sideways scrolling');
      assert.deepEqual(page.errors,[]);
    }finally{await page.close2();}
  }
});

(async()=>{let pass=0,fail=0;for(const t of tests){try{await t.f();pass++;console.log('PASS',t.n);}catch(e){fail++;console.log('FAIL',t.n,'\n   ',e.message);}}
  console.log(`\n${pass} passed, ${fail} failed`);process.exit(fail?1:0);})();
