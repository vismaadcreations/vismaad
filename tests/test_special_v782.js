// Special coupons + customer spend/profit record.
const {makeBackend,openApp,waitIdle,writes}=require('./harness');
const assert=require('assert');
const NOW=Date.now(),iso=ms=>new Date(ms).toISOString();
const TODAY=(d=>d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0'))(new Date());
const T0=iso(NOW-3*86400e3);
const base={isGST:true,shipping:0,dispatchMethod:'indiapost',invoiceStatus:'Active',updatedAt:T0,invUpdatedAt:T0};
// Asha: 2 GST bills (one with WhatsApp only, other with phone +91) + 1 cancelled. Bina: a non-GST hand-delivered bill with no cost.
const INVS=[
  Object.assign({},base,{id:'I1',invNo:'VC/1',invDate:'2026-11-01',grandTotal:2100,costPrice:1050,shippingCost:118,custName:'Asha',custWhatsapp:'98765 43210'}),
  Object.assign({},base,{id:'I2',invNo:'VC/2',invDate:'2026-12-01',grandTotal:1050,costPrice:525,shippingCost:0,custName:'Asha K',custPhone:'+91 9876543210',custWhatsapp:'9123456780'}),
  Object.assign({},base,{id:'I3',invNo:'VC/3',invDate:'2026-12-02',grandTotal:5000,costPrice:2000,shippingCost:100,custName:'Asha',custPhone:'9876543210',invoiceStatus:'Cancelled'}),
  Object.assign({},base,{id:'I4',invNo:'VC/4',invDate:'2026-12-03',isGST:false,grandTotal:1200,costPrice:0,dispatchMethod:'hand',custName:'Bina',custPhone:'9000000001',itemsArr:[{desc:'Suit',qty:1,unitPrice:1200,costPrice:0}]}),
  Object.assign({},base,{id:'I5',invNo:'VC/5',invDate:'2026-12-04',grandTotal:1500,costPrice:700,custName:'NoPhone'}),
];
const tests=[];const T=(n,f)=>tests.push({n,f});
async function start({vp,inv=INVS,cpn=[]}={}){
  const be=makeBackend();
  be.sheets.Invoices=inv.map(x=>Object.assign({},x));be.sheets.Coupons=cpn.map(x=>Object.assign({},x));
  const page=await openApp(be,{vc_inv:inv,vc_coupons:cpn});
  if(vp)await page.setViewportSize(vp);
  await page.waitForTimeout(1500);await waitIdle(page,60000);
  return {be,page};
}
const near=(a,b,m)=>assert.ok(Math.abs(a-b)<0.02,m+': '+a+' vs '+b);
async function U(name,fn){T(name,async()=>{const {page}=await start();try{await fn(page);}finally{await page.close2();}});}

// ── unit: special codes ──
U('Special code: made with the amount inside, normalised, refuses bad amounts',async p=>{
  const r=await p.evaluate(()=>({
    a:cpnMakeSpecialCode(150,()=>0,[]),n1:cpnNormCode('vc s150 aaaa'),n2:cpnNormCode('VC-S5-AAAA'),n3:cpnNormCode('VC-S600-AAAA'),
    n4:cpnNormCode('VC-S150-AAA1'),n5:cpnNormCode('VC-50-AAAA'),amt:cpnCodeAmount('VC-S150-AAAA'),amt2:cpnCodeAmount('VC-75-AAAA'),
    bad:cpnMakeSpecialCode(9999,()=>0,[]),inj:cpnNormCode('VC-S150-<img>')}));
  assert.equal(r.a,'VC-S150-AAAA');assert.equal(r.n1,'VC-S150-AAAA');assert.equal(r.n2,'');assert.equal(r.n3,'');
  assert.equal(r.n4,'','1 is not a code letter');assert.equal(r.n5,'VC-50-AAAA');assert.equal(r.amt,150);assert.equal(r.amt2,75);
  assert.equal(r.bad,'');assert.equal(r.inj,'');
});
U('Special code avoids codes already taken',async p=>{
  const r=await p.evaluate(()=>{let i=0;const seq=[0,0,0,0,0.99,0,0,0];return cpnMakeSpecialCode(50,()=>seq[(i++)%seq.length],['VC-S50-AAAA']);});
  assert.notEqual(r,'VC-S50-AAAA');assert.match(r,/^VC-S50-[A-Z2-9]{4}$/);
});
U('Special amount check: 10 to 500 whole rupees only',async p=>{
  const r=await p.evaluate(()=>[cpnSpecialAmt(10),cpnSpecialAmt('150'),cpnSpecialAmt(500),cpnSpecialAmt(9),cpnSpecialAmt(501),cpnSpecialAmt(75.5),cpnSpecialAmt('abc'),cpnSpecialAmt(-50),cpnSpecialAmt(null)]);
  assert.deepEqual(r,[10,150,500,0,0,0,0,0,0]);
});
U('Special coupon applies; a sheet edit of its amount is refused',async p=>{
  const r=await p.evaluate(t=>{const c={code:'VC-S150-AAAA',amount:150,special:true,status:'active'};
    return{ok:cpnCheckApply(c,1500,t).ok,min:cpnCheckApply(c,1499,t).reason,
      edited:cpnCheckApply(Object.assign({},c,{amount:400}),2000,t).reason,
      str:cpnCheckApply(Object.assign({},c,{special:'TRUE'}),2000,t).ok,
      notSpecial:cpnCheckApply(Object.assign({},c,{special:false}),2000,t).reason,
      auto:cpnCheckApply({code:'VC-50-AAAA',amount:50,status:'active'},2000,t).ok};},TODAY);
  assert.equal(r.ok,true);assert.equal(r.min,'min');assert.equal(r.edited,'notusable');assert.equal(r.str,true,'sheet reads TRUE as text');
  assert.equal(r.notSpecial,'notusable');assert.equal(r.auto,true,'auto coupons unchanged');
});
U('Validity: special coupons use their own days (30/60/90), others 30',async p=>{
  const r=await p.evaluate(()=>[cpnDaysOf({special:true,days:60}),cpnDaysOf({special:true,days:'90'}),cpnDaysOf({special:true,days:45}),cpnDaysOf({days:90}),cpnDaysOf(null)]);
  assert.deepEqual(r,[60,90,30,30,30]);
});
U('Special message: name, code, amount, validity; no line breaks from the name',async p=>{
  const m=await p.evaluate(()=>cpnMsgEarn({code:'VC-S150-AAAA',amount:150,expDate:'2027-01-08',special:true},'Asha\nX'));
  assert.ok(m.includes('VC-S150-AAAA')&&m.includes('₹150')&&m.includes('08-Jan-2027')&&m.includes('Hi Asha X,'));
  assert.ok(/special/i.test(m));
});
// ── unit: profit per bill ──
U('Profit per bill: GST bill takes GST off sale, cost and postage',async p=>{
  const f=await p.evaluate(i=>cpnBillProfit(i,130),INVS[0]);
  near(f.paid,2100,'paid');near(f.profit,2000-1000-100,'profit');assert.equal(f.est,false);assert.equal(f.void,false);
});
U('Profit per bill: non-GST with no cost uses the P&L 20% estimate; hand delivery has no postage',async p=>{
  const f=await p.evaluate(i=>cpnBillProfit(i,130),INVS[3]);
  near(f.profit,1200-1000,'profit');assert.equal(f.est,true);
});
U('Profit per bill: missing postage uses the average, marked estimated',async p=>{
  const f=await p.evaluate(i=>cpnBillProfit(i,118),Object.assign({},INVS[1],{shippingCost:0}));
  near(f.profit,1000-500-100,'profit');assert.equal(f.est,true);
});
U('Profit per bill: cancelled bill is void; junk input does not crash',async p=>{
  const r=await p.evaluate(i=>[cpnBillProfit(i,130).void,cpnBillProfit(null,130).void,cpnBillProfit({grandTotal:'abc'},'x').paid],INVS[2]);
  assert.deepEqual(r,[true,true,0]);
});
// ── unit: customers ──
U('Customers: bills joined by any shared number; no-phone bills left out; cancelled not counted',async p=>{
  const r=await p.evaluate(()=>cpnCustomers(invoices,[],130));
  assert.equal(r.length,2);
  const a=r.find(x=>x.name.startsWith('Asha'));
  assert.equal(a.orders,2);assert.equal(a.bills.length,3);near(a.paid,3150,'paid');near(a.profit,900+500-130/1.18,'profit');assert.equal(a.est,true);
  assert.equal(a.name,'Asha K','name from the latest live bill');
  assert.ok(a.phones.includes('9876543210')&&a.phones.includes('9123456780'));
  assert.equal(r[0].name,'Asha K','sorted by total paid');
});
U('Customers: coupons given and used are counted for the customer',async p=>{
  const r=await p.evaluate(()=>{const c=[{id:'S1',code:'VC-S100-AAAA',amount:100,status:'used',phones:'9123456780',special:true},{id:'C1',code:'VC-50-BBBB',amount:50,status:'active',phones:'9876543210'},{id:'C2',status:'offered',phones:'9876543210',amount:50},{id:'C3',code:'VC-50-CCCC',amount:50,status:'active',phones:'9000000001'}];
    const a=cpnCustomers(invoices,c,130).find(x=>x.name.startsWith('Asha'));return{given:a.cpnGiven,used:a.cpnUsed,usedAmt:a.cpnUsedAmt};});
  assert.deepEqual(r,{given:2,used:1,usedAmt:100});
});
U('Customers: search by name or number',async p=>{
  const r=await p.evaluate(()=>{const l=cpnCustomers(invoices,[],130);return[cpnCustSearch(l,'bina').length,cpnCustSearch(l,'43210').length,cpnCustSearch(l,'zzz').length,cpnCustSearch(l,'').length];});
  assert.deepEqual(r,[1,1,0,2]);
});
// ── integration ──
for(const vp of [{width:390,height:844},{width:1280,height:800}]){
  T('Give a special coupon from the customer record ('+vp.width+'px)',async()=>{
    const {be,page}=await start({vp});
    try{
      await page.evaluate(()=>showSubPage('coupons'));await page.waitForTimeout(500);
      await page.evaluate(()=>{document.getElementById('cpn-cust').open=true});await page.fill('#vc-cust-q','asha');await page.waitForTimeout(500);
      const rows=await page.locator('#vc-cust-list .list-row').count();assert.equal(rows,1);
      await page.locator('#vc-cust-list button',{hasText:'Open'}).first().click();
      await page.waitForSelector('#vc-cust-modal.open');
      const txt=await page.locator('#vc-cust-modal').innerText();
      assert.ok(txt.includes('VC/1')&&txt.includes('VC/2')&&txt.includes('VC/3'),'all bills listed');
      assert.ok(/cancelled/i.test(txt),'cancelled shown as such');
      assert.ok(txt.includes('₹3,150'),'total paid');
      const blurred=await page.evaluate(()=>getComputedStyle(document.querySelector('#vc-cust-modal .money-val')).filter);
      assert.ok(/blur/.test(blurred),'amounts hidden until Show');
      await page.locator('#vc-cust-modal button',{hasText:'Give special coupon'}).click();
      await page.locator('#vc-cust-modal button',{hasText:'₹75'}).click();
      await page.selectOption('#vc-spc-days','60');
      await page.fill('#vc-spc-note','<b>loyal</b>');
      await page.locator('#vc-cust-modal button',{hasText:'Create coupon'}).click();
      await page.waitForSelector('#vc-cust-made .btn');
      await page.evaluate(async()=>{for(let i=0;i<3;i++){await vcxPush();await new Promise(r=>setTimeout(r,200));}});
      const c=(be.sheets.Coupons||[]).find(x=>String(x.code||'').startsWith('VC-S75-'));
      assert.ok(c,'on the sheet');assert.equal(String(c.special),'true');assert.equal(+c.amount,75);assert.equal(+c.days,60);assert.equal(c.status,'active');
      assert.ok(String(c.phones).includes('9876543210'));assert.equal(c.note,'<b>loyal</b>');
      const html=await page.locator('#vc-cust-modal').innerHTML();assert.ok(!html.includes('<b>loyal'),'note escaped');
      // send starts the 60 days
      await page.evaluate(()=>{window.open=()=>({});});
      await page.locator('#vc-cust-made button',{hasText:'Copy message'}).click();
      const exp=await page.evaluate(code=>vcCpnList().find(x=>x.code===code).expDate,c.code);
      assert.equal(exp,await page.evaluate(t=>cpnAddDays(t,60),TODAY));
      // usable by code on a bill
      const ok=await page.evaluate(code=>cpnCheckApply(cpnByCode(vcCpnList(),code),2000,today()).ok,c.code);assert.ok(ok);
      // found by phone on the form
      const pick=await page.evaluate(()=>_vcCpnPick('9876543210',2000,''));assert.equal(pick&&pick.amount,75);
      // shows as special on the list
      await page.locator('#vc-cust-modal .modal-close').click();
      await page.evaluate(()=>vcCpnRenderPage());
      assert.ok((await page.locator('#vc-cpn-page').innerText()).match(/⭐|[\uE900-\uE9FF]/));
      const ov=await page.evaluate(()=>document.documentElement.scrollWidth-window.innerWidth);assert.ok(ov<=1,'no sideways scroll: '+ov);
      assert.deepEqual(page.errors,[]);
    }finally{await page.close2();}
  });
}
T('Amount box refuses over ₹500 and nothing is made',async()=>{
  const {be,page}=await start();
  try{
    await page.evaluate(()=>{showSubPage('coupons');vcCustOpen('9000000001');vcSpcForm();});
    await page.fill('#vc-spc-amt','600');
    await page.locator('#vc-cust-modal button',{hasText:'Create coupon'}).click();await page.waitForTimeout(300);
    assert.equal(await page.evaluate(()=>vcCpnList().filter(c=>_cpnB(c.special)).length),0);
    assert.ok(/₹10 and ₹500/.test(await page.locator('#vc-spc-msg').innerText()));
  }finally{await page.close2();}
});
T('Waiting coupons show "See record", which opens that customer',async()=>{
  const cfg={id:'cfg',on:true,start:'2026-01-01',base:0.3,updatedAt:T0};
  const off={id:'CI1',invId:'I1',invNo:'VC/1',name:'Asha',phones:'9876543210',grand:2100,amount:50,status:'offered',updatedAt:T0};
  const {page}=await start({cpn:[cfg,off]});
  try{
    await page.evaluate(()=>vcCpnPrompt());
    await page.locator('#vc-cpn-modal button',{hasText:'See record'}).first().click();
    await page.waitForSelector('#vc-cust-modal.open');
    const z=await page.evaluate(()=>[+getComputedStyle(document.getElementById('vc-cust-modal')).zIndex,+getComputedStyle(document.getElementById('vc-cpn-modal')).zIndex]);
    assert.ok(z[0]>z[1],'record shows on top');
    assert.ok((await page.locator('#vc-cust-modal').innerText()).includes('VC/2'));
  }finally{await page.close2();}
});
T('A special coupon made on another phone arrives and can be used here',async()=>{
  const sp={id:'S1',special:true,code:'VC-S200-WXYZ',amount:200,days:90,status:'active',phones:'9000000001',name:'Bina',note:'x',activeAt:T0,updatedAt:iso(NOW-60000)};
  const {be,page}=await start();
  try{
    be.sheets.Coupons=[Object.assign({},sp,{special:'TRUE',amount:'200',days:'90'})];
    await page.evaluate(()=>vcCpnFresh());
    const r=await page.evaluate(()=>{const c=vcCpnGet('S1');return{ok:cpnCheckApply(c,2000,today()).ok,days:cpnDaysOf(c)};});
    assert.deepEqual(r,{ok:true,days:90});
  }finally{await page.close2();}
});
T('Security: a name with HTML/script on a bill is shown as text, not run',async()=>{
  const bad=Object.assign({},INVS[3],{id:'I9',invNo:'VC/9',custName:'<img src=x onerror="window.__x=1">',custPhone:'9000000009'});
  const {page}=await start({inv:INVS.concat([bad])});
  try{
    await page.evaluate(()=>{showSubPage('coupons');});await page.evaluate(()=>{document.getElementById('cpn-cust').open=true});await page.fill('#vc-cust-q','9000000009');await page.waitForTimeout(500);
    await page.evaluate(()=>vcCustOpen('9000000009'));await page.waitForTimeout(300);
    assert.equal(await page.evaluate(()=>document.querySelectorAll('#vc-cust-modal img,#vc-cust-list img').length),0);
    assert.equal(await page.evaluate(()=>window.__x),undefined);
    const r=await page.evaluate(()=>[cpnNormCode('VC-S050-AAAA'),cpnNormCode('VC-S0150-AAAA'),vcCustFind("1');alert(1)//"),vcCustFind('')]);
    assert.deepEqual(r,['','',null,null]);
    assert.deepEqual(page.errors,[]);
  }finally{await page.close2();}
});

(async()=>{let pass=0,fail=0;
  for(const t of tests){try{await t.f();pass++;console.log('PASS',t.n);}catch(e){fail++;console.log('FAIL',t.n,'\n   ',e.message.split('\n')[0]);}}
  console.log(`\n${pass} passed, ${fail} failed`);process.exit(fail?1:0);})();
