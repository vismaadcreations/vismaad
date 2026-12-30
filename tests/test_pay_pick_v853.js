// Choosing a received payment on the bill: name and phone in each row, the right one first, search. Made-up data only.
const {makeBackend,openApp,waitIdle}=require('./harness');
const assert=require('assert');
const NOW=Date.now(),iso=ms=>new Date(ms).toISOString(),ago=m=>iso(NOW-m*6e4);
const PH={width:390,height:844},SM={width:320,height:640},LP={width:1366,height:768};
const U=i=>'6339123400'+String(i).padStart(2,'0');
const al=(i,amount,m,payer)=>({id:'U'+U(i),utr:U(i),amount,txnAt:ago(m),payer,src:'sms'});
const cl=(i,amount,m,phone,x)=>({id:'C'+i,amount,price:Math.ceil(amount),createdAt:ago(m),phone:phone||'',address:'',pin:'',status:'open',...x});
const rec=(i,c)=>({id:'U'+U(i),utr:U(i),claimId:c});
// Seven payments, saved oldest first. 6 came without a QR (no phone).
function data(n=7){
  const l=[[1,1859.98,700,'SATNAM S','+91 98765 00001'],[2,944.98,500,'NEHA SHARMA','9876500002'],[3,944.99,400,'RAVI KUMAR','919876500003'],[4,944.97,300,'','9876500004'],[5,1249.95,200,'GURLEEN KAUR','+44 7700 900123'],[6,944.95,150,'POOJA V',''],[7,2100,90,'MEENA','9876500007']].slice(0,n);
  return{claims:l.filter(x=>x[4]).map(x=>cl(x[0],x[1],x[2]+5,x[4])),alerts:l.map(x=>al(x[0],x[1],x[2],x[3])),recs:l.filter(x=>x[4]).map(x=>rec(x[0],'C'+x[0]))};
}
async function start(d=data(),vp=PH){
  const be=makeBackend();be.sheets.PayClaims=d.claims;be.sheets.PayRecs=d.recs;be.sheets.BankAlerts=d.alerts;
  const page=await openApp(be,{vc_pay_claims:d.claims,vc_pay_recs:d.recs,vc_bank_alerts:d.alerts,vc_s:{address:'A',phone:'9999999999',bizName:'T',upiId:'x@upi',upiName:'T'}});
  await page.setViewportSize(vp);await page.waitForTimeout(1200);await waitIdle(page,60000);
  await page.evaluate(()=>{vcPayPromptCheck=()=>{};checkReviewPopup=()=>{};document.querySelectorAll('.modal-bg.open').forEach(x=>x.classList.remove('open'));showPage('invoice',document.getElementById('bnav-invoice'));vcFormMode('online');});
  await page.waitForTimeout(300);
  return page;
}
const tests=[];const T=(n,f)=>tests.push({n,f});
const P=(n,f,d,vp)=>T(n,async()=>{const p=await start(d?d():undefined,vp);try{await f(p);assert.deepEqual(p.errors,[]);}finally{await p.close2();}});
const open=async p=>{await p.locator('#vc-paylink-card button',{hasText:'Link a received payment'}).click();await p.waitForSelector('#ui-sheet-bg');await p.waitForTimeout(450);};
const rows=p=>p.$$eval('#ui-sheet-bg .pk-row',l=>l.map(x=>x.innerText.replace(/\s+/g,' ').trim()));
const amts=p=>p.$$eval('#ui-sheet-bg .pk-row .pp-a',l=>l.map(x=>x.textContent.trim()));
const form=(p,x)=>p.evaluate(x=>{if(x.wa!=null)document.getElementById('c-whatsapp').value=x.wa;if(x.ph!=null)document.getElementById('c-phone').value=x.ph;if(x.price)items[0].unitPrice=x.price;if(x.ship!=null)document.getElementById('shipping').value=x.ship;recalc();},x);
const NEWEST=['₹2,100','₹944.95','₹1,249.95','₹944.97','₹944.99','₹944.98','₹1,859.98'];

// ── unit ──
P('Order: same phone in any format, else same amount, else newest first',async p=>{
  const r=await p.evaluate(()=>{
    const row=(k,paid,at,phone)=>({key:k,paid,pays:[{txnAt:at}],utrs:[],claim:phone?{phone}:null}),L=[row('a',945,'2026-12-01T10:00:00Z','9876500001'),row('b',944.9,'2026-12-02T10:00:00Z','+91 98765 00002'),row('c',2000,'2026-12-03T10:00:00Z',''),row('d',930,'2026-12-04T10:00:00Z','447700900123')];
    const f=(ph,due)=>payPickOrder(L,ph,due).map(x=>x.r.key+(x.why?':'+x.why:'')).join(' ');
    return[f([],0),f(['098765 00001'],0),f(['','+919876500002'],2000),f([],945),f(['\u202a+44 7700 900123\u202c'],0),f(['12'],NaN),f(null,-5),payPickOrder(null,[],0).length];});
  assert.deepEqual(r,['d c b a','a:phone d c b','b:phone d c a','b:amount a:amount d c','d:phone c b a','d c b a','d c b a',0]);
});
P('Same phone twice: the one with the bill\'s amount is first, then the newest',async p=>{
  const r=await p.evaluate(()=>payPickOrder([1,2,3].map(i=>({key:'k'+i,paid:i*100,pays:[{txnAt:'2026-12-0'+i+'T10:00:00Z'}],utrs:[],claim:{phone:'9876500001'}})),['9876500001'],100).map(x=>x.r.key).join());
  assert.equal(r,'k1,k3,k2');
});
// ── rows ──
P('Each row: amount, time in words, name and phone; no reference number when there is a phone',async p=>{
  await open(p);const t=(await rows(p)).find(x=>x.includes('1,859.98'));
  assert.match(t,/₹1,859\.98/);assert.match(t,/(Today|Yesterday) \d+:\d\d [ap]m/);assert.match(t,/Satnam S · 98765 00001/);assert.ok(!/Ref|\+91/.test(t),t);
  assert.match((await rows(p)).find(x=>x.includes('1,249.95')),/Gurleen Kaur · \+44 ?7700 ?900123/);
});
P('No phone: payer\'s name and reference. No name: phone only',async p=>{
  await open(p);const l=await rows(p);assert.match(l.find(x=>x.includes('944.95')),new RegExp('Pooja V · Ref '+U(6)));
  assert.match(l.find(x=>x.includes('944.97')),/[ap]m 98765 00004$/);
});
P('Cash and marked-paid sales with neither name nor phone still say what they are',async p=>{
  await open(p);const l=await rows(p);assert.match(l.find(x=>x.includes('500')),/Cash/);assert.match(l.find(x=>x.includes('700')),/No name or phone/);
},()=>{const d=data(2);d.claims.push(cl(8,700,60,'',{paidMark:'bank',paidAt:ago(50)}));d.recs.push({id:'UM1765350000000123',utr:'M1765350000000123',mode:'cash',amount:500,at:ago(40),src:'manual'});return d;});
P('Nothing on the bill yet: newest first and no labels',async p=>{await open(p);assert.deepEqual(await amts(p),NEWEST);assert.equal(await p.locator('.pk-why').count(),0);});
// ── right one first ──
P('Phone on the bill (WhatsApp box): that payment is on top, marked',async p=>{
  await form(p,{wa:'98765 00001',price:945});await open(p);
  assert.match((await rows(p))[0],/1,859\.98.*Same phone number/);assert.equal(await p.locator('.pk-why').count(),1);
});
P('Phone on the bill (Phone box) works too',async p=>{await form(p,{ph:'+91 9876500003'});await open(p);assert.match((await rows(p))[0],/944\.99.*Same phone number/);});
P('No phone match: payments of the bill\'s total first, marked Same amount',async p=>{
  await form(p,{wa:'9876599999',price:945,ship:0});await open(p);const l=await rows(p);
  const g=await p.evaluate(()=>calcTotals(items,0,0).grandIncl);assert.ok(Math.abs(g-945)<1,'total '+g);
  assert.deepEqual((await amts(p)).slice(0,4),['₹944.95','₹944.97','₹944.99','₹944.98']);assert.ok(l.slice(0,4).every(x=>/Same amount/.test(x)));assert.ok(!l.slice(4).some(x=>/Same/.test(x)));
});
P('Cash typed on the bill is taken off before the amounts are compared',async p=>{
  await form(p,{price:1445,ship:0});await p.fill('#vc-pay-cash','500');await open(p);assert.match((await rows(p))[0],/944\.95.*Same amount/);
});
// ── choosing ──
P('A tap links that payment and closes the list; nothing links by itself',async p=>{
  await form(p,{wa:'98765 00001'});await open(p);assert.equal(await p.evaluate(()=>_vcPayLink),null);
  await p.locator('.pk-row',{hasText:'2,100'}).click();assert.equal(await p.locator('#ui-sheet-bg').count(),0);
  assert.equal(await p.evaluate(()=>_vcPayLink.claimId),'C7');assert.match(await p.innerText('#vc-paylink-card'),/2,100\.00/);
  // v15.68.0 (owner's rule): the payment's number is the WhatsApp number, the one typed before becomes the Phone
  assert.equal(await p.inputValue('#c-whatsapp'),'+91 98765 00007');assert.equal(await p.inputValue('#c-phone'),'98765 00001');
});
P('Cancel, Escape and a tap outside close it without linking',async p=>{
  await open(p);await p.click('.ui-sheet-cancel');assert.equal(await p.locator('#ui-sheet-bg').count(),0);
  await open(p);await p.keyboard.press('Escape');assert.equal(await p.locator('#ui-sheet-bg').count(),0);
  await open(p);await p.mouse.click(195,8);assert.equal(await p.locator('#ui-sheet-bg').count(),0);assert.equal(await p.evaluate(()=>_vcPayLink),null);
});
P('Billed on the other phone while the list was open: says so, links nothing',async p=>{
  await open(p);await p.evaluate(()=>{payClaims.find(c=>c.id==='C7').invId='X';});await p.locator('.pk-row',{hasText:'2,100'}).click();
  assert.equal(await p.evaluate(()=>_vcPayLink),null);assert.match(await p.innerText('body'),/no longer waiting for a bill/);
});
P('No payments waiting: a message, no empty list',async p=>{await p.click('#vc-paylink-card >> text=Link a received payment');assert.equal(await p.locator('#ui-sheet-bg').count(),0);assert.match(await p.innerText('body'),/No received payment waiting/);},()=>({claims:[],alerts:[],recs:[]}));
P('Walk-in bill: same list, stays Walk-in',async p=>{await p.evaluate(()=>vcFormMode('walkin'));await open(p);await p.locator('.pk-row').first().click();assert.equal(await p.evaluate(()=>!!_vcWalk&&_vcPayLink.claimId),'C7');});
// ── search ──
P('Search box only when there are more than 5',async p=>{await open(p);assert.equal(await p.locator('#pk-q').count(),0);assert.equal((await rows(p)).length,5);},()=>data(5));
P('Search by name, phone, amount; none found says so; clearing brings all back',async p=>{
  await open(p);const q=async t=>{await p.fill('#pk-q',t);return amts(p);};
  assert.deepEqual(await q('neha'),['₹944.98']);assert.deepEqual(await q('98765 00004'),['₹944.97']);assert.deepEqual(await q('1860'),['₹1,859.98']);assert.deepEqual(await q(U(6)),['₹944.95']);
  assert.deepEqual(await q('\u202a+91 98765 00002\u202c'),['₹944.98']);assert.deepEqual(await q('+44 7700 900123'),['₹1,249.95']);
  assert.deepEqual(await q('zzz'),[]);assert.match(await p.innerText('.ui-sheet'),/Nothing found/);assert.deepEqual(await q(''),NEWEST);
  await q('neha');await p.locator('.pk-row').click();assert.equal(await p.evaluate(()=>_vcPayLink.claimId),'C2');
});
P('Phone: opening does not bring up the keyboard; with the keyboard up the list sits above it',async p=>{
  await open(p);assert.notEqual(await p.evaluate(()=>document.activeElement.id),'pk-q');
  await p.evaluate(()=>{Object.defineProperty(window.visualViewport,'height',{value:500,configurable:true});window.visualViewport.dispatchEvent(new Event('resize'));});
  const b=await p.locator('#ui-sheet-bg').boundingBox();assert.ok(b.y+b.height<=501,JSON.stringify(b));assert.ok(await p.locator('.pk-row').first().isVisible());
});
P('Laptop: the list stays open when the window changes size while searching',async p=>{await open(p);await p.click('#pk-q');await p.evaluate(()=>window.dispatchEvent(new Event('resize')));assert.equal(await p.locator('#pk-q').count(),1);},null,LP);
// ── safety ──
P('Security: code planted in payer, phone, id, reference or search never runs',async p=>{
  await open(p);await p.fill('#pk-q','<img src=x onerror=window.__x=1>');await p.fill('#pk-q','');
  for(let i=0,n=await p.locator('.pk-row').count();i<n;i++){await p.evaluate(()=>vcPayUnlinkBill());if(i)await open(p);await p.locator('.pk-row').nth(i).click();}
  await p.waitForTimeout(200);assert.equal(await p.evaluate(()=>window.__x),undefined);assert.equal(await p.locator('#vc-paylink-card img').count(),0);
},()=>{const x='<img src=x onerror=window.__x=1>',d=data();d.alerts.forEach(a=>a.payer=x);d.claims[1].phone=x;d.claims.push(cl("8');window.__x=1;('",99,5,x,{paidMark:'bank',paidAt:ago(3)}));return d;});
P('Odd saved values do not break the list',async p=>{await open(p);assert.ok(!/NaN|undefined|Invalid|null/.test((await rows(p)).join()));},()=>{const d=data();d.alerts.push({id:'U'+U(9),utr:U(9),amount:'77',txnAt:'',payer:null},{id:'U'+U(10),utr:U(10),amount:88,txnAt:'2099-01-01T00:00:00Z',payer:9});d.claims[0].phone=9876500001;return d;});
P('300 payments: opens and searches in under half a second',async p=>{
  const ms=await p.evaluate(()=>{const t=performance.now();vcPayLinkPick(document.querySelector('#vc-paylink-card button'));const q=document.getElementById('pk-q');q.value='9';q.dispatchEvent(new Event('input'));return performance.now()-t;});assert.ok(ms<500,ms+' ms');
},()=>{const d=data();for(let i=0;i<300;i++)d.alerts.push({id:'U7'+(1e10+i),utr:'7'+(1e10+i),amount:100+i,txnAt:ago(i),payer:'P'+i,src:'sms'});return d;});
for(const vp of [SM,PH,LP])P('Layout '+vp.width+'px: on screen, no sideways scroll, rows big enough, long names fit',async p=>{
  await form(p,{wa:'98765 00001'});await open(p);const b=await p.locator('.ui-sheet').boundingBox();
  assert.ok(b.x>=0&&b.y>=0&&b.x+b.width<=vp.width&&b.y+b.height<=vp.height,JSON.stringify(b));
  assert.ok(await p.evaluate(()=>{const s=document.querySelector('.ui-sheet');return s.scrollWidth<=s.clientWidth+1;}));
  const r=await p.$$eval('.pk-row',l=>l.map(x=>x.getBoundingClientRect().height));assert.ok(r.every(h=>h>=44),r.join());
  const q=await p.locator('#pk-q').boundingBox();assert.ok(q.height>=40,'search '+q.height);
  await p.locator('.pk-row').last().scrollIntoViewIfNeeded();await p.locator('.pk-row').last().click();assert.ok(await p.evaluate(()=>!!_vcPayLink));
},()=>{const d=data();d.alerts[0].payer='SATNAM SINGH HARBHAJAN SINGH RAMGARHIA AND SONS TRADING COMPANY';return d;},vp);
(async()=>{let pass=0,fail=0;
  for(const t of tests){try{await t.f();pass++;console.log('PASS',t.n);}catch(e){fail++;console.log('FAIL',t.n,'\n   ',e.message.split('\n').slice(0,6).join(' '));}}
  console.log(`\n${pass} passed, ${fail} failed`);process.exit(fail?1:0);})();
