// v15.39.0: simpler Payments page (three boxes, newest first, JUST IN, one or two buttons + "…", search).
const {makeBackend,openApp,waitIdle}=require('./harness');
const assert=require('assert');
const NOW=Date.now(),MIN=6e4,iso=ms=>new Date(ms).toISOString(),ago=m=>iso(NOW-m*MIN);
const PH={width:390,height:844},SM={width:320,height:640},LP={width:1366,height:768};
const U=i=>'63391234000'+i;
const al=(i,amount,m,payer)=>({id:'U'+U(i),utr:U(i),amount,txnAt:ago(m),payer,src:'sms'});
const cl=(i,amount,m,phone,x)=>({id:'C'+i,amount,price:Math.ceil(amount),createdAt:ago(m),phone:phone||'',address:'',pin:'',status:'open',...x});
const rec=(i,c,x)=>({id:'U'+U(i),utr:U(i),claimId:c,...x});
const INV={id:'I1',invNo:'INV/2026-27/086',invDate:ago(3000).slice(0,10),grandTotal:2750,invoiceStatus:'Active',custName:'Pooja Verma',custPhone:'9876500006',custState:'Punjab',itemsArr:[],invUpdatedAt:ago(3000)};
function data(x={}){return Object.assign({
  // made in this order on purpose: the newest payment belongs to neither the last nor the first sale
  claims:[cl(1,1850,110,'9876500001',{address:'B-12, Vikas Puri, New Delhi',pin:'110018',addrSentMs:NOW-36e5}),cl(2,2449.93,2000,'9876500002',{address:'H No 214, Model Town, Ludhiana',pin:'141001'}),
    cl(3,3199.96,1520,'9876500003',{address:'House 88, Ambala',pin:'134003',addrOkMs:NOW-72e5,confirmedAt:ago(100)}),
    cl(4,2249.94,25,'9876500004'),cl(5,1549.97,300,'9876500005',{remindedMs:NOW-54e5}),cl(6,2750,3110,'9876500006',{invId:'I1',invNo:INV.invNo})],
  alerts:[al(1,1850,95,'NEHA SHARMA'),al(2,2449.93,4,'HARPREET KAUR'),al(3,3199.96,1500,'GURLEEN K'),al(4,1650,40,'RAVI KUMAR'),al(5,500,2900,'SUNITA'),al(6,2750,3100,'POOJA V')],
  recs:[rec(1,'C1'),rec(2,'C2'),rec(3,'C3'),rec(5,'',{notSale:true,nsReason:'other'}),rec(6,'C6',{invId:'I1',invNo:INV.invNo})],inv:[INV]},x);}
async function start(d=data(),vp=PH,open=true){
  const be=makeBackend();be.sheets.PayClaims=d.claims;be.sheets.PayRecs=d.recs;be.sheets.BankAlerts=d.alerts;be.sheets.Invoices=d.inv;
  const page=await openApp(be,{vc_pay_claims:d.claims,vc_pay_recs:d.recs,vc_bank_alerts:d.alerts,vc_inv:d.inv,vc_s:{address:'A',phone:'9999999999',bizName:'T',upiId:'x@upi',upiName:'T'}});
  await page.setViewportSize(vp);await page.waitForTimeout(1200);await waitIdle(page,60000);
  await page.evaluate(()=>{window.__open=[];window.open=u=>{window.__open.push(u);return{};};vcPayPromptCheck=()=>{};checkReviewPopup=()=>{};});
  if(open){await page.evaluate(()=>showSubPage('payments'));await page.waitForTimeout(900);
    await page.evaluate(()=>{document.querySelectorAll('.modal-bg.open,.modal-overlay.open,[id$=-modal].open').forEach(x=>x.classList.remove('open'));vcPayRender();});await page.waitForTimeout(100);}
  return{be,page};
}
const tests=[];const T=(n,f)=>tests.push({n,f});
const P=(n,f,d,vp)=>T(n,async()=>{const {be,page}=await start(d?d():undefined,vp);try{await f(page,be);assert.deepEqual(page.errors,[]);}finally{await page.close2();}});
const amts=(p,s)=>p.$$eval(s+' .pp-row .pp-a',l=>l.map(x=>x.childNodes[0].textContent.trim()));
const row=(p,t)=>p.locator('#vc-pay .pp-row',{hasText:t}).first();
const menu=async(p,t)=>{await row(p,t).locator('.pp-more').click();return p.$$eval('.ui-sheet-item',l=>l.map(x=>x.textContent));};
const pick=(p,t)=>p.locator('.ui-sheet-item',{hasText:t}).first().click();
const claim=(p,id)=>p.evaluate(i=>payClaims.find(c=>c.id===i),id);

// ── unit ──
P('Times: just now, minutes, today, yesterday, older, date only, junk',async p=>{
  const r=await p.evaluate(()=>{const n=Date.parse('2026-12-28T13:41:00Z');return['2026-12-28T13:40:40Z','2026-12-28T13:37:00Z','2026-12-28T17:37:00+05:30','2026-12-27T14:52:00+05:30','2026-12-05T00:05:00+05:30','2026-12-28','2026-12-28T10:17:00','junk','',null,'2026-12-27T19:00:00Z'].map(x=>_payWhen(x,n));});
  assert.deepEqual(r,['Just now','4 min ago','Today 5:37 pm','Yesterday 2:52 pm','05-12-2026 12:05 am','Today','Today 10:17 am','','','','Today 12:30 am']);
});
P('Received today: Indian day, billed ones count, Not a sale does not, cash and marked-paid sales do',async p=>{
  const r=await p.evaluate(()=>{const n=Date.parse('2026-12-28T13:41:00Z'),A=(u,a,t)=>({utr:'63391234000'+u,amount:a,txnAt:t});
    const v=payView([A(1,100,'2026-12-27T19:00:00Z'),A(2,200,'2026-12-27T17:00:00Z'),A(3,400,'2026-12-28T10:00:00+05:30'),A(4,800,'2026-12-28T11:00:00+05:30')],
      [{utr:'633912340003',invId:'I1'},{utr:'633912340004',notSale:true},{utr:'M1765350000000123',mode:'cash',amount:50,at:'2026-12-28',src:'manual'}],
      [{id:'C1',amount:1000,price:1000,paidMark:'bank',paidAt:'2026-12-28T05:00:00Z',createdAt:'2026-12-26T05:00:00Z'}],n);
    return payToday(v,n);});
  assert.deepEqual(r,{n:4,sum:1550});
});
P('Search rule: amount (also rounded), name, phone, reference, bill number; junk finds nothing',async p=>{
  const r=await p.evaluate(()=>{const f={amts:[2449.93,2450],text:'HARPREET KAUR INV/2026-27/086',nums:['633912340002','919876500002']};
    return['2450','2449.93','2,450','₹2450','24','harpreet','kaur harp','98765 00002','0002','086','inv/2026','450','1650','<img>','zzz','.*',' '].map(q=>payFind(q,f));});
  assert.deepEqual(r,[true,true,true,true,true,true,true,true,true,true,true,false,false,false,false,false,true]);
});
// ── page ──
P('Opening on a phone: boxes and the newest payment are on the first screen',async p=>{
  const y=await row(p,'2,449.93').boundingBox();assert.ok(y.y+y.height<PH.height,'fits '+JSON.stringify(y));
  const t=await p.innerText('.pp-boxes');assert.match(t,/Received today/);assert.match(t,/To bill\s*4/);assert.match(t,/Waiting\s*2/);
  assert.match(await p.innerText('.pp-top'),/Checked just now/);
});
P('Received list is newest first; only the one from the last 30 minutes says JUST IN',async p=>{
  assert.deepEqual(await amts(p,'#pp-recv'),['₹2,449.93','₹1,650','₹1,850','₹3,199.96']);
  assert.equal(await p.locator('.pp-new').count(),1);assert.match(await row(p,'2,449.93').innerText(),/JUST IN[\s\S]*4 min ago|4 min ago[\s\S]*JUST IN/);
  assert.deepEqual(await amts(p,'#pp-wait'),['₹2,249.94','₹1,549.97']);
});
P('Each payment has at most two buttons and "…"; far fewer buttons than before',async p=>{
  const n=await p.$$eval('#vc-pay .pp-row',l=>l.map(r=>r.querySelectorAll('button:not(.pp-more)').length));
  assert.ok(n.every(x=>x>=1&&x<=2),n.join());
  assert.ok(await p.evaluate(()=>[...document.querySelectorAll('#vc-pay button')].filter(b=>b.checkVisibility({contentVisibilityAuto:true})&&!b.closest('details:not([open])>div')).length)<=24);
});
P('Nothing is lost: "…" on a received sale has the details and every old button',async p=>{
  const o=(await menu(p,'1,850')).join('|');
  for(const x of ['Open chat','Check address','Address OK','Change address','Unlink Ref '+U(1)])assert.ok(o.includes(x),x+' in '+o);
  const t=await p.innerText('.ui-sheet-title');for(const x of ['Ref '+U(1),'B-12, Vikas Puri','110018','price ₹1,850'])assert.ok(t.includes(x),x+' in '+t);
  await pick(p,'Address OK');assert.ok((await claim(p,'C1')).addrOkMs);assert.match(await row(p,'1,850').innerText(),/Address confirmed/);
});
P('"…" on an unlinked payment: Confirm, Copy, Not a sale; Link and Make bill on the row',async p=>{
  const o=(await menu(p,'1,650')).join('|');for(const x of ['Confirm','Copy ₹','Not a sale'])assert.ok(o.includes(x),x+' in '+o);
  await pick(p,'Not a sale');assert.ok(await p.isVisible('#vc-pay-ns-modal.open'));
  await p.evaluate(()=>document.getElementById('vc-pay-ns-modal').classList.remove('open'));
  await row(p,'1,650').locator('button:has-text("Link to order")').click();await pick(p,'2,249.94');
  assert.equal(await p.evaluate(u=>payRecs.find(r=>r.utr===u).claimId,U(4)),'C4');
});
P('"…" on a waiting sale: Chat, Mark paid, + Payment, address, Cancel',async p=>{
  const o=(await menu(p,'2,249.94')).join('|');for(const x of ['Open chat','Mark paid','+ Payment','Add address','Cancel'])assert.ok(o.includes(x),x+' in '+o);
  await pick(p,'Mark paid');assert.ok(await p.isVisible('#vc-pay-man-modal.open'));
});
P('Remind and QR work from the row; the reminder shows',async p=>{
  await row(p,'2,249.94').locator('button:has-text("Remind")').click();assert.match(await p.evaluate(()=>__open[0]),/wa\.me\/919876500004/);assert.match(await row(p,'2,249.94').innerText(),/Reminded just now/);
  await row(p,'2,249.94').locator('button:has-text("QR")').click();assert.ok(await p.isVisible('#vc-take-modal.open'));
});
P('Confirm opens the customer\'s chat and then leaves the row; Make bill opens the bill page',async p=>{
  await row(p,'2,449.93').locator('button:has-text("Confirm")').click();assert.match(await p.evaluate(()=>__open[0]),/919876500002/);
  assert.ok(!/Confirm\b/.test((await row(p,'2,449.93').locator('button').allInnerTexts()).join('|')));
  assert.ok((await menu(p,'2,449.93')).some(x=>/Confirm/.test(x)),'can be sent again from …');await p.click('.ui-sheet-cancel');
  await row(p,'2,449.93').locator('button:has-text("Make bill")').click();await p.waitForTimeout(400);
  assert.equal(await p.evaluate(()=>_vcPayLink&&_vcPayLink.claimId),'C2');
});
// v15.88.0: a payment already confirmed to the customer says so, with the time (on the page the app draws ✅ as its own line icon)
P('Confirmed to customer shows with its time, under the name, only on confirmed payments',async p=>{
  const t=await row(p,'3,199.96').innerText();assert.match(t,/98765 00003\s*\S? Confirmed to customer · (Today|Yesterday) \d+:\d\d [ap]m\s*\S? Address confirmed/);
  assert.equal(await p.locator('#vc-pay .pp-s:has-text("Confirmed to customer")').count(),1);
  assert.equal(await row(p,'3,199.96').locator('button:has-text("Confirm")').count(),0);
  assert.equal(await row(p,'2,449.93').locator('button:has-text("Confirm")').count(),1);
  await p.fill('#pp-q','3199');await p.waitForTimeout(250);assert.match(await p.innerText('#pp-found'),/Confirmed to customer/);
});
P('Tapping Confirm shows the line at once; so does confirming a payment with no order, and Confirm again renews the time',async p=>{
  await row(p,'2,449.93').locator('button:has-text("Confirm")').click();assert.match(await row(p,'2,449.93').innerText(),/Confirmed to customer · Just now/);
  await menu(p,'1,650');await pick(p,'Confirm on WhatsApp');const t=await row(p,'1,650').innerText();assert.match(t,/Confirmed to customer · Just now/);assert.match(t,/Which order is this for/);
  await menu(p,'3,199.96');await pick(p,'Confirm again');assert.match(await row(p,'3,199.96').innerText(),/Confirmed to customer · Just now/);
});
P('Confirmed time that is missing its clock, is junk or carries code: line stays plain and safe; empty = not confirmed',async p=>{
  const r=await p.evaluate(()=>{const f=(c,l)=>{const d=document.createElement('div');d.innerHTML=_payRowHtml({key:'C:C1',claim:{id:'C1',confirmedAt:c},pays:(l||[]).map(x=>({utr:'633912340001',amount:5,txnAt:'2026-12-05',verified:true,confirmedAt:x})),utrs:['633912340001'],paid:5,check:'bank',confirmed:!!(c||(l||[]).some(Boolean))});return[...d.querySelectorAll('.pp-s')].map(x=>x.textContent).filter(x=>/Confirmed to/.test(x)).join('|')+(d.querySelector('img')?'BAD':'');};
    return[f('2026-12-05'),f('junk'),f('<img src=x onerror=window.__x=1>'),f(''),f('',['2026-12-05','2026-12-07']),f('2026-12-09',['2026-12-07'])];});
  const L='✅ Confirmed to customer';assert.deepEqual(r,[L+' · 05-12-2026',L,L,'',L+' · 07-12-2026',L+' · 09-12-2026']);
});
P('Marked paid but not seen in the bank: warning and "Seen in bank app" on the row',async p=>{
  assert.match(await row(p,'2,249.94').innerText(),/Not checked with bank/);
  await row(p,'2,249.94').locator('button:has-text("Seen in bank app")').click();await p.waitForTimeout(200);
  assert.equal((await claim(p,'C4')).paidMark,'bank');
},()=>{const d=data();Object.assign(d.claims[3],{paidMark:'customer',paidAt:ago(5)});return d;});
P('Paid in parts: what is in and what is left shows, with Bill now on the row',async p=>{
  const r=row(p,'2,249.94'),t=await r.innerText();assert.match(t,/₹1,000\.00 received/);assert.equal(await r.locator('button:has-text("Bill now")').count(),1);
  assert.ok((await menu(p,'2,249.94')).includes('Show QR'));
},()=>{const d=data();d.alerts.push(al(7,1000,20,'X'));d.recs.push(rec(7,'C4'));return d;});
// ── bottom lines ──
P('Bottom lines are closed at first, open on a tap and stay open when the page refreshes itself',async p=>{
  assert.ok(!(await p.isVisible('text=Paste by hand')));await p.click('#pp-miss>summary');assert.ok(await p.isVisible('text=Paste by hand'));
  await p.click('text=Paste by hand');await p.fill('#vc-pay-paste','INR half typed');await p.evaluate(()=>vcPayRefresh());
  assert.equal(await p.inputValue('#vc-pay-paste'),'INR half typed');assert.ok(await p.isVisible('#vc-pay-paste'));
  assert.equal(await p.evaluate(()=>document.activeElement.id),'vc-pay-paste');
  await p.click('#pp-billed>summary');await p.evaluate(()=>vcPayRefresh());assert.ok(await p.isVisible('#pp-billed >> text=INV/2026-27/086'));
  await p.click('#pp-ns>summary');await p.click('#pp-ns button:has-text("Undo")');assert.ok((await amts(p,'#pp-recv')).includes('₹500'));
});
P('Paste box opens by itself when the clipboard cannot be read, even with its line closed',async p=>{await p.evaluate(()=>_payShowBox());assert.ok(await p.isVisible('#vc-pay-paste'));});
P('Part-paid bill shows as its own card above the bottom lines',async p=>{assert.match(await p.innerText('#pp-part'),/INV\/2026-27\/086[\s\S]*₹2,750\.00 of ₹5,000\.00/);},()=>{const d=data();d.inv=[{...INV,grandTotal:5000}];return d;});
// ── search ──
P('Search finds waiting, received, billed and Not a sale; clearing brings the page back; typing survives a refresh',async p=>{
  const q=async t=>{await p.fill('#pp-q',t);await p.waitForTimeout(250);return p.innerText('#vc-pay-body');};
  let t=await q('2450');assert.match(t,/2,449\.93/);assert.ok(!/1,650/.test(t));
  t=await q('pooja');assert.match(t,/2,750[\s\S]*INV\/2026-27\/086/);assert.match(t,/Billed/);
  t=await q('sunita');assert.match(t,/Not a sale/);t=await q('9876500005');assert.match(t,/1,549\.97/);assert.match(t,/Waiting/);
  t=await q('9999');assert.match(t,/Nothing found/);
  await q('1650');await p.focus('#pp-q');await p.evaluate(()=>vcPayRefresh());assert.equal(await p.inputValue('#pp-q'),'1650');assert.equal(await p.evaluate(()=>document.activeElement.id),'pp-q');
  await p.click('#pp-qx');assert.equal((await amts(p,'#pp-recv')).length,4);assert.equal(await p.inputValue('#pp-q'),'');
});
P('Search starts empty each time the page is opened',async p=>{await p.fill('#pp-q','1650');await p.evaluate(()=>{closeSubPage();showSubPage('payments')});await p.waitForTimeout(300);assert.equal(await p.inputValue('#pp-q'),'');assert.equal(await p.locator('#pp-recv').count(),1);});
P('Boxes: To bill and Waiting jump to their list',async p=>{await p.click('.pp-boxes button:has-text("Waiting")');await p.waitForTimeout(900);const b=await p.locator('#pp-wait').boundingBox();assert.ok(b.y<PH.height*.6,'y '+b.y);});
P('Last checked is honest: shows the real age when the sheet cannot be reached',async p=>{// read in the same step: the page's own check of the sheet may finish in between and rightly say "just now"
 const say=ms=>p.evaluate(ms=>{_vcPayPullAt=ms?Date.now()-ms:0;vcPayRender();return document.querySelector('.pp-top').innerText;},ms);assert.match(await say(5*6e4),/Checked 5 min ago/);assert.match(await say(0),/Not checked yet/);});
P('Empty shop: zeros and plain words, no error',async p=>{const t=await p.innerText('#vc-pay');assert.match(t,/₹0/);assert.match(t,/Everything received is billed/);assert.match(t,/Nobody to wait for/);},()=>data({claims:[],alerts:[],recs:[],inv:[]}));
P('Two waiting sales of the same amount still warn, above the lists',async p=>{const w=await p.locator('.pp-warn',{hasText:'same amount'}).boundingBox(),r=await p.locator('#pp-recv').boundingBox();assert.ok(w.y<r.y);},()=>{const d=data();d.claims.push(cl(9,2249.94,20,'9876500009'));return d;});
// ── security ──
P('Security: code planted in payer, phone, address, id, reference or search box never runs',async p=>{
  for(const q of ['','1','<img src=x onerror=window.__x=1>']){await p.fill('#pp-q',q);await p.waitForTimeout(250);}
  await p.fill('#pp-q','');await p.waitForTimeout(250);for(const m of await p.$$('#vc-pay .pp-more')){await m.evaluate(b=>b.click());await p.waitForTimeout(60);await p.evaluate(()=>uiCloseSheet());}
  assert.equal(await p.evaluate(()=>window.__x),undefined);assert.equal(await p.locator('#vc-pay img').count(),0);
},()=>{const x='<img src=x onerror=window.__x=1>';const d=data();d.alerts.forEach(a=>a.payer=x);d.claims.forEach((c,i)=>{c.address=x;c.phone=i%2?x:c.phone;});d.claims.push({...cl(8,99,5,x),id:"C8');window.__x=1;('"});d.recs[3].nsNote=x;d.recs[4].invNo=x;d.claims[5].invNo=x;return d;});
P('Odd saved values (missing dates, text amounts, future times) do not break the page',async p=>{assert.ok(await p.locator('#pp-recv').count());assert.ok(!/NaN|undefined|Invalid/.test(await p.innerText('#vc-pay')));},()=>{const d=data();d.alerts.push({id:'U'+U(8),utr:U(8),amount:'77',txnAt:'',payer:null,src:'sms'},{id:'U'+U(9),utr:U(9),amount:'88.5',txnAt:iso(NOW+864e5),src:'sms'});d.claims.push({id:'C10'},{id:'C11',amount:'abc',createdAt:'x'});return d;});
P('500 payments: page draws in under half a second',async p=>{const ms=await p.evaluate(()=>{const t=performance.now();vcPayRender();return performance.now()-t;});assert.ok(ms<500,ms+' ms');},()=>{const d=data();for(let i=0;i<500;i++)d.alerts.push({id:'U7'+(1e10+i),utr:'7'+(1e10+i),amount:100+i,txnAt:ago(i*30),payer:'P'+i,src:'sms'});return d;});
// ── sizes ──
for(const vp of [SM,PH,LP])P('Layout '+vp.width+'px: no sideways scroll, buttons big enough'+(vp===LP?', lists side by side':''),async p=>{
  assert.ok(await p.evaluate(()=>{const s=document.getElementById('sub-page-scroll');return document.documentElement.scrollWidth<=innerWidth+1&&s.scrollWidth<=s.clientWidth+1;}));
  const b=await p.$$eval('#vc-pay .pp-row button',l=>l.map(x=>x.getBoundingClientRect()).map(r=>[r.width,r.height,r.right]));
  assert.ok(b.every(([w,h,r])=>w>=36&&h>=30&&r<=vp.width),JSON.stringify(b));
  const a=await p.locator('#pp-recv').boundingBox(),w=await p.locator('#pp-wait').boundingBox();
  if(vp===LP)assert.ok(Math.abs(a.y-w.y)<2&&w.x>a.x+a.width-1);else assert.ok(w.y>=a.y+a.height);
},null,vp);
(async()=>{let pass=0,fail=0;
  for(const t of tests.filter((t,i)=>(!process.env.ONLY||t.n.includes(process.env.ONLY))&&(!process.env.PART||i%+process.env.PART.split('/')[1]===process.env.PART.split('/')[0]-1))){try{await t.f();pass++;console.log('PASS',t.n);}catch(e){fail++;console.log('FAIL',t.n,'\n   ',e.message.split('\n').slice(0,4).join(' '));}}
  console.log(`\n${pass} passed, ${fail} failed`);process.exit(fail?1:0);})();
