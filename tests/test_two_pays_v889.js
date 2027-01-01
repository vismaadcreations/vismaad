// v15.89.0: two or more payments (separate QR codes) on one bill. Made-up data only. PART=1/4 runs a quarter, ONLY='part of a name'.
const {makeBackend,openApp,waitIdle}=require('./harness');const assert=require('assert');
const PH={width:390,height:844},SM={width:320,height:640},LP={width:1366,height:768},X='"><img src=x onerror=window.hk=1>';
const NOW=Date.now(),ist=n=>new Date(NOW+198e5-n*864e5).toISOString().slice(0,10),at=(n,h='00:01')=>ist(n)+'T'+h+':00+05:30',T0=new Date(NOW-36e5).toISOString();
const U=i=>'6339123400'+String(i).padStart(2,'0');
const SET={address:'Addr 1',phone:'9999999999',bizName:'Test Biz',gstin:'03ABCDE1234F1Z5',gstEnabled:true,gstStartDate:'2025-04-01',upiId:'x@upi',upiName:'T',updatedAt:T0};
// one QR sale and its payment: amount, days ago, phone
const pay=(i,amt,n,phone,o={})=>({al:{id:'U'+U(i),utr:U(i),amount:amt,txnAt:at(n,o.h),payer:o.payer||'P '+i,src:'sms'},
  cl:o.noQr?null:{id:'C'+i,amount:amt,price:o.price||Math.ceil(amt),createdAt:at(n+1),phone,address:o.address||'',pin:o.pin||'',user:o.user||'',status:'open',...o.cl},rec:{id:'U'+U(i),utr:U(i),claimId:'C'+i}});
const BASE=()=>[pay(1,2499.97,3,'+91 98765 00011',{address:'House 1, Model Town',pin:'141002'}),pay(2,1999.98,1,'9876500011',{address:'Other Street 9',pin:'141001'}),pay(3,945.96,0,'9876500002'),pay(4,1859.98,2,'9876500003')];
const PART=(process.env.PART||'').split('/').map(Number),tests=[];
async function start(vp=PH,o={}){
  const ps=(o.pays||BASE)(),c=ps.map(p=>p.cl).filter(Boolean),a=ps.map(p=>p.al),r=ps.filter(p=>p.cl).map(p=>p.rec).concat(o.recs||[]),be=makeBackend(o.be||{}),cp=o.cpn||[];
  Object.assign(be.sheets,{PayClaims:c,PayRecs:r,BankAlerts:a,Coupons:cp,Settings:[{id:'settings',...SET}]});
  const p=await openApp(be,{vc_s:SET,vc_pay_claims:c,vc_pay_recs:r,vc_bank_alerts:a,vc_coupons:cp});
  await p.setViewportSize(vp);await p.waitForTimeout(800);await waitIdle(p,60000);
  await p.evaluate(m=>{vcPayPromptCheck=()=>{};checkReviewPopup=()=>{};checkFollowupPopup=()=>{};window.asked=[];_payAsk=async(t,b)=>{asked.push(t+': '+b);return window.say!==false;};document.querySelectorAll('.modal-bg.open').forEach(x=>x.classList.remove('open'));showPage('invoice',document.getElementById('bnav-invoice'));vcFormMode(m);},o.mode||'online');
  p.be=be;return p;
}
const T=(n,f,o,vp)=>tests.push({n,f:async()=>{const p=await start(vp,o);try{await f(p);assert.deepEqual(p.errors,[]);assert.equal(await p.evaluate(()=>window.hk),undefined);}finally{await p.close2();}}});
const link=(p,k)=>p.evaluate(k=>vcPayLinkHere(k),k),add=(p,k)=>p.evaluate(k=>vcPayAddHere(k),k),card=p=>p.innerText('#vc-paylink-card'),sum=p=>p.innerText('#summary-box'),v=(p,i)=>p.inputValue('#'+i);
const fill=(p,prices,ship=0)=>p.evaluate(([pr,sh])=>{document.getElementById('c-name').value='Asha Test';document.getElementById('c-state').value='Punjab';while(items.length<pr.length)addItem();pr.forEach((x,i)=>items[i].unitPrice=x);_shipManual=true;document.getElementById('shipping').value=sh;renderItems();recalc();},[prices,ship]);
const gen=p=>p.evaluate(async()=>{_invSyncedThisSession=true;await generateInvoice();return invoices.length;});
const keys=p=>p.evaluate(()=>_plAll().map(l=>l.key).join());
const V=p=>p.evaluate(()=>{const v=vcPayViewNow(),f=l=>l.map(r=>r.key+(r.invNo?'='+r.invNo.slice(-3):'')).sort().join();return{bill:f(v.toBill),done:f(v.done),wait:v.waiting.length};});

T('By tapping: the second payment is offered, Add, Generate: one bill, both billed, both references, paise of both',async p=>{
  await p.evaluate(()=>vcPayStartBill('C:C1'));await fill(p,[2450,1950],100);
  assert.match(await card(p),/Same customer also paid ₹1,999\.98/);assert.doesNotMatch(await card(p),/945|1,859/);
  await p.locator('.pl-s button').click();
  const c=await card(p);assert.match(c,/2,499\.97[\s\S]*1,999\.98[\s\S]*2 payments\s+₹4,499\.95/);assert.doesNotMatch(c,/also paid/);
  assert.match(await sum(p),/UPI payment adjustment\s+−₹0\.05/);assert.match(await sum(p),/Bill total = paid\s+₹4,499\.95/);
  const before=await V(p);assert.equal(before.done,'');assert.equal(before.bill,'C:C1,C:C2,C:C3,C:C4');
  assert.equal(await gen(p),1);
  const b=await p.evaluate(()=>{const i=invoices[0];return{g:i.grandTotal,a:i.qrAdj,r:i.payRefs,d:i.invDate,n:i.itemCount,gst:i.gstAmt,paid:payInvPaid(i,vcPayViewNow()),html:getInvHtml(i).replace(/<[^>]+>/g,' ')};});
  assert.equal(b.g,4499.95);assert.equal(b.a,0.05);assert.equal(b.r,U(1)+','+U(2));assert.equal(b.d,ist(1));assert.equal(b.n,2);assert.equal(b.paid,4499.95);assert.ok(b.html.includes(U(1))&&b.html.includes(U(2)));
  assert.deepEqual(await V(p),{bill:'C:C3,C:C4',done:'C:C1=001,C:C2=001',wait:0});
  assert.deepEqual(await p.evaluate(()=>[asked.length,_vcPayLink,document.querySelectorAll('.pl-r').length]),[0,null,0]);
  await p.waitForTimeout(1500);await waitIdle(p);const s=p.be.sheets;
  for(const i of [1,2]){assert.ok(s.PayClaims.find(c=>c.id==='C'+i).invId,'sale '+i+' reached the sheet');assert.ok(s.PayRecs.find(c=>c.utr===U(i)).invId,'payment '+i+' reached the sheet');}
  assert.equal(s.Invoices[0].payRefs,U(1)+','+U(2));
});
T('Pick from the list: payments on the bill are not in it, same number first, the rest can be added (3 in all)',async p=>{
  await link(p,'C:C1');await fill(p,[2500,2000,946]);
  const open=()=>p.locator('#vc-paylink-card button',{hasText:'Add another payment'}).click(),rows=()=>p.$$eval('#ui-sheet-bg .pk-row',l=>l.map(x=>x.innerText.replace(/\s+/g,' ')));
  await open();await p.waitForSelector('.pk-row');assert.match(await p.innerText('.ui-sheet'),/Add which payment\?/);
  let l=await rows();assert.equal(l.length,3);assert.match(l[0],/1,999\.98.*Same phone number/);assert.ok(!l.join().includes('2,499.97'));
  await p.locator('.pk-row').first().click();await p.waitForTimeout(400);await open();await p.waitForSelector('.pk-row');l=await rows();assert.equal(l.length,2);
  await p.locator('.pk-row',{hasText:'945.96'}).click();assert.equal(await keys(p),'C:C1,C:C2,C:C3');assert.match(await card(p),/3 payments\s+₹5,445\.91/);
  await gen(p);assert.equal((await V(p)).done,'C:C1=001,C:C2=001,C:C3=001');assert.equal(await p.evaluate(()=>invoices[0].grandTotal),5445.91);
});
T('Remove: each on its own, in any order; nothing is saved; the same payment cannot be added twice',async p=>{
  await link(p,'C:C1');await add(p,'C:C2');await add(p,'C:C2');await add(p,'C:C1');assert.equal(await keys(p),'C:C1,C:C2');
  const s=await p.evaluate(()=>JSON.stringify([payClaims,payRecs]));
  await p.locator('.pl-x').nth(1).click();assert.equal(await keys(p),'C:C1');assert.match(await card(p),/also paid ₹1,999\.98/);
  await add(p,'C:C2');await p.locator('.pl-x').first().click();assert.equal(await keys(p),'C:C2');assert.match(await card(p),/also paid ₹2,499\.97/);
  await p.locator('.pl-x').first().click();assert.equal(await p.evaluate(()=>_vcPayLink),null);assert.match(await card(p),/Link a received payment/);
  assert.equal(await p.evaluate(()=>JSON.stringify([payClaims,payRecs])),s);
});
T('Date: the later payment, whichever was linked first; back to the other when removed; typed by hand stays',async p=>{
  await link(p,'C:C2');await add(p,'C:C1');assert.equal(await v(p,'inv-date'),ist(1));
  await p.evaluate(()=>vcPayUnlinkBill('C:C2'));assert.equal(await v(p,'inv-date'),ist(3));
  await p.evaluate(d=>{const e=document.getElementById('inv-date');e.value=d;vcInvDateTyped(e);},ist(5));await add(p,'C:C2');assert.equal(await v(p,'inv-date'),ist(5));
});
T('Address: the first payment\'s, never mixed; the second one\'s only when the bill has none',async p=>{
  await link(p,'C:C1');await add(p,'C:C2');assert.deepEqual([await v(p,'c-address'),await v(p,'c-pin')],['House 1, Model Town','141002']);
  await p.evaluate(()=>{resetInvoiceForm();vcFormMode('online');});await link(p,'C:C3');await add(p,'C:C2');assert.deepEqual([await v(p,'c-address'),await v(p,'c-pin'),await v(p,'c-whatsapp')],['Other Street 9','141001','+91 98765 00002']);
});
T('First one has only a username: the number of the second goes on the bill; usernames are matched too',async p=>{
  await link(p,'C:C1');assert.match(await card(p),/also paid ₹700/);assert.equal(await v(p,'c-whatsapp'),'');await add(p,'C:C3');assert.equal(await v(p,'c-whatsapp'),'+91 98765 00002');
},{pays:()=>[pay(1,500,1,'',{user:'@asha.t'}),pay(2,700,1,'',{user:'Asha.T'}),pay(3,900,1,'9876500002')]});
T('Sums: short asks, over asks, No makes no bill; more than Rs 10 apart is never adjusted',async p=>{
  await link(p,'C:C1');await add(p,'C:C2');await fill(p,[5000]);await p.evaluate(()=>{window.say=false;});assert.equal(await gen(p),0);
  assert.match((await p.evaluate(()=>asked.splice(0))).join(),/Bill is more than the payment.*500\.05 more than the payments/);assert.match(await sum(p),/Payments: ₹4,499\.95/);
  await fill(p,[4000]);assert.equal(await gen(p),0);assert.match((await p.evaluate(()=>asked.splice(0))).join(),/Paid more than the bill.*499\.95/);
  assert.equal((await V(p)).done,'');assert.equal(await keys(p),'C:C1,C:C2');
});
T('Cash typed on the bill, and cash taken with a QR, join the two payments',async p=>{
  await link(p,'C:C1');await add(p,'C:C2');await fill(p,[1000,700]);await p.fill('#vc-pay-cash','300');assert.match(await card(p),/Paid by UPI \+ Cash/);assert.match(await sum(p),/Matches the payments/);
  await gen(p);const i=await p.evaluate(()=>{const i=invoices[0];return[i.grandTotal,i.payCash,i.payUpi,i.qrAdj,payInvPaid(i,vcPayViewNow())];});assert.deepEqual(i,[1700,500,1200,0,1700]);
},{pays:()=>[pay(1,500,1,'9876500011'),pay(2,700,1,'9876500011',{price:900,cl:{cash:200}})],recs:[{id:'UM1765350000000123',utr:'M1765350000000123',mode:'cash',amount:200,at:at(1),src:'manual',claimId:'C2',takeCash:true}]});
T('No QR sale: a bank payment and a payment added by hand can be added, and leave "to bill"',async p=>{
  await link(p,'U:'+U(1));await add(p,'U:'+U(2));await add(p,'U:M1765350000000124');await fill(p,[1500]);assert.match(await card(p),/3 payments\s+₹1,500/);await gen(p);
  const r=await V(p);assert.equal(r.bill,'');assert.equal(await p.evaluate(()=>payInvPaid(invoices[0],vcPayViewNow())),1500);assert.equal(await p.evaluate(()=>payRecs.find(r=>r.utr[0]==='M').amount),300);
},{pays:()=>[pay(1,500,1,'',{noQr:1}),pay(2,700,1,'',{noQr:1})],recs:[{id:'UM1765350000000124',utr:'M1765350000000124',mode:'gpay',amount:300,at:at(1),src:'manual'}]});
T('A hand-added payment alone also leaves "to bill" (was: it stayed)',async p=>{
  await link(p,'U:M1765350000000124');await fill(p,[300]);await gen(p);assert.equal((await V(p)).bill,'');
},{pays:()=>[],recs:[{id:'UM1765350000000124',utr:'M1765350000000124',mode:'bank',amount:300,at:at(1),src:'manual'}]});
// ── coupons ──
const K=(i,a,o)=>({id:'K'+i,code:'VC-'+a+'-AB'+i+'D',amount:a,status:'used',claimId:'C'+i,usedClaimId:'C'+i,phones:'9876500011',expDate:ist(-20),updatedAt:T0,...o}),KC=(i,a)=>({cpnId:'K'+i,cpnCode:'VC-'+a+'-AB'+i+'D',cpnAmt:a,listPrice:2000});
T('A coupon on each QR: both come off, the total matches, both are used by this bill and come back when it is cancelled',async p=>{
  await link(p,'C:C1');await add(p,'C:C2');await fill(p,[2000,2000]);const s=await sum(p);assert.match(s,/Coupon VC-50-AB1D\s+−₹50/);assert.match(s,/Coupon VC-75-AB2D\s+−₹75/);assert.match(s,/Matches the payments/);
  await gen(p);const r=await p.evaluate(()=>{const i=invoices[0];return[i.grandTotal,i.discount,i.cpnAmt,i.cpnId,asked.length,vcCpnGet('K1').usedInvId===i.id,vcCpnGet('K2').usedInvId===i.id,/50\.00[\s\S]*75\.00/.test(getInvHtml(i))||/75\.00[\s\S]*50\.00/.test(getInvHtml(i))];});
  assert.deepEqual(r,[3875,125,50,'K1',0,true,true,true]);
  assert.deepEqual(await p.evaluate(()=>cpnReconcile(vcCpnList(),payClaims,[{...invoices[0],invoiceStatus:'Cancelled'}],()=>true).map(c=>c.id+c.status)),['K1active','K2active']);
},{pays:()=>[pay(1,1950,1,'9876500011',{cl:KC(1,50)}),pay(2,1925,1,'9876500011',{cl:KC(2,75)})],cpn:[K(1,50),K(2,75)]});
T('Coupons follow Remove: the second\'s goes with it; removing the first moves the second\'s up',async p=>{
  const off=()=>p.evaluate(()=>{const d=formDiscParts();return[d.cpn,d.cpnX,_vcCpnForm&&_vcCpnForm.id];});
  await link(p,'C:C1');await add(p,'C:C2');await fill(p,[2000,2000]);assert.deepEqual(await off(),[50,75,'K1']);
  await p.evaluate(()=>vcPayUnlinkBill('C:C2'));assert.deepEqual(await off(),[50,0,'K1']);
  await add(p,'C:C2');await p.evaluate(()=>vcPayUnlinkBill('C:C1'));assert.deepEqual(await off(),[75,0,'K2']);
  await p.evaluate(()=>vcPayUnlinkBill('C:C2'));await p.waitForTimeout(500);assert.deepEqual(await off(),[0,0,null]);
},{pays:()=>[pay(1,1950,1,'9876500011',{cl:KC(1,50)}),pay(2,1925,1,'9876500011',{cl:KC(2,75)})],cpn:[K(1,50),K(2,75)]});
T('Only the second QR had a coupon: it is the bill\'s coupon',async p=>{
  await link(p,'C:C1');await add(p,'C:C2');await fill(p,[2000,2000]);assert.match(await sum(p),/Matches the payments/);await gen(p);assert.deepEqual(await p.evaluate(()=>[invoices[0].cpnId,invoices[0].grandTotal]),['K2',3925]);
},{pays:()=>[pay(1,2000,1,'9876500011'),pay(2,1925,1,'9876500011',{cl:KC(2,75)})],cpn:[K(2,75)]});
// ── two devices ──
for(const [n,gone,left] of [['second','C2','C:C1'],['first','C1','C:C2']])T('The '+n+' was billed on the other device: stops before a bill, says which, keeps the other',async p=>{
  await link(p,'C:C1');await add(p,'C:C2');await fill(p,[4500]);const i=gone[1];
  Object.assign(p.be.sheets.PayClaims.find(c=>c.id===gone),{invId:'Z9',invNo:'INV/2026-27/077',updatedAt:new Date(Date.now()+5000).toISOString()});Object.assign(p.be.sheets.PayRecs.find(c=>c.utr===U(i)),{invId:'Z9',invNo:'INV/2026-27/077',updatedAt:new Date(Date.now()+5000).toISOString()});
  assert.equal(await gen(p),0);assert.equal(await keys(p),left);assert.match(await p.innerText('body'),new RegExp((i==='1'?'2,499\\.97':'1,999\\.98')+' was already billed on another device'));
  assert.equal(await p.evaluate(()=>payClaims.find(c=>c.invId).invNo),'INV/2026-27/077');
});
T('Two quick taps on Generate make one bill',async p=>{
  await link(p,'C:C1');await add(p,'C:C2');await fill(p,[4500]);
  const n=await p.evaluate(async()=>{_invSyncedThisSession=true;await Promise.all([generateInvoice(),generateInvoice(),new Promise(r=>setTimeout(r,20)).then(generateInvoice)]);return invoices.length;});assert.equal(n,1);
});
T('A payment removed while the sheet is read: no bill',async p=>{
  await link(p,'C:C1');await add(p,'C:C2');await fill(p,[4500]);
  const n=await p.evaluate(async()=>{_invSyncedThisSession=true;const g=generateInvoice();await new Promise(r=>setTimeout(r,0));vcPayUnlinkBill('C:C2');await g;return invoices.length;});assert.equal(n,0);assert.equal(await keys(p),'C:C1');
});
T('No internet: the bill is still made from what this device knows',async p=>{
  await link(p,'C:C1');await add(p,'C:C2');await fill(p,[4500]);await p.evaluate(()=>{_vcxRead=async()=>{throw new Error('offline');};});assert.equal(await gen(p),1);assert.equal((await V(p)).done,'C:C1=001,C:C2=001');
});
// ── customer tabs, reload ──
T('Customer tabs and a reload keep both payments; a payment on another tab is not offered',async p=>{
  await link(p,'C:C1');await add(p,'C:C2');await fill(p,[4500]);await p.evaluate(()=>{vcTabSaveNow();});
  await p.evaluate(()=>vcPayStartBill('C:C5'));assert.equal(await keys(p),'C:C5');assert.doesNotMatch(await card(p),/also paid/);
  await p.evaluate(()=>{vcTabSaveNow();});await p.reload();await p.waitForTimeout(1200);await waitIdle(p);await p.evaluate(()=>{vcTabsEnsure();const t=_vcTabs.find(t=>t.snap&&t.snap.payLink&&t.snap.payLink.key==='C:C1');_vcTabActive=t.id;vcTabApply(t.snap);});
  assert.equal(await keys(p),'C:C1,C:C2');assert.match(await card(p),/2 payments/);assert.equal(await v(p,'inv-date'),ist(1));
},{pays:()=>BASE().concat(pay(5,1200,0,'9876500011'))});
T('A form kept from the last version, or spoiled in storage, opens without fault',async p=>{
  for(const m of [undefined,null,'x',{},[null,5,{},{key:'C:C2'}]])await p.evaluate(m=>{const l=_plOf(_payRowByKey('C:C1'));if(m!==undefined)l.more=m;_vcPayLink=l;vcPayLinkCard();recalc();},m),assert.equal(await keys(p),'C:C1');
});
T('Walk-in bill and a repeat of an old QR: note on the right payment',async p=>{
  await link(p,'C:C4');await add(p,'U:'+U(9));const l=await p.$$eval('.pl-r',l=>l.map(x=>x.innerText));assert.doesNotMatch(l[0],/Same QR/);assert.match(l[1],/Same QR was already paid/);assert.ok(await p.evaluate(()=>_vcWalk));assert.equal(await v(p,'c-address'),'');
},{mode:'walk',pays:()=>BASE().concat(pay(9,2499.97,0,'',{noQr:1}))});
T('The same payment linked alone: as before, with the amount, number and time',async p=>{
  await link(p,'C:C1');await fill(p,[2500]);const c=await card(p);assert.match(c,/2,499\.97/);assert.match(c,/98765 00011/);assert.doesNotMatch(c,/payments\s+₹/);await gen(p);assert.deepEqual(await p.evaluate(()=>[invoices[0].grandTotal,invoices[0].payRefs]),[2499.97,U(1)]);
});
// ── safety: text from the sheet ──
T('Code hidden in sheet data is shown as text or dropped, never run',async p=>{
  await p.evaluate(x=>{payClaims.forEach(c=>{c.phone=c.id==='C1'?x:c.phone;c.user=x;});payClaims.push({...payClaims[1],id:"C9');hk=1;//",amount:50,paidMark:'bank',paidAt:x,cpnId:'K9',cpnCode:x,cpnAmt:'5'});},X);
  await link(p,'C:C2');const ks=await p.evaluate(()=>vcPayViewNow().toBill.map(r=>r.key));for(const k of ks)await add(p,k);
  await fill(p,[100]);await p.waitForTimeout(200);assert.equal(await p.locator('#vc-paylink-card img,#summary-box img').count(),0);
  for(let n=await p.locator('.pl-x').count();n>0;n--)await p.locator('.pl-x').first().click();assert.equal(await p.evaluate(()=>_vcPayLink),null);
});
// ── layout ──
for(const vp of [SM,PH,LP])T('Layout '+vp.width+'px: fits, no sideways scroll, buttons big enough',async p=>{
  await link(p,'C:C1');
  const m=()=>p.evaluate(()=>{const c=document.getElementById('vc-paylink-card'),b=c.getBoundingClientRect(),h=[...c.querySelectorAll('.pl-x,.pl-s .btn')].map(x=>x.getBoundingClientRect());return{wide:document.documentElement.scrollWidth>innerWidth+1||c.scrollWidth>c.clientWidth+1,small:h.some(r=>r.height<43.5),out:h.some(r=>r.right>b.right||r.left<b.left)};});
  assert.deepEqual(await m(),{wide:false,small:false,out:false});if(process.env.SHOT){await p.locator('#vc-paylink-card').scrollIntoViewIfNeeded();await p.screenshot({path:process.env.SHOT+vp.width+'-1.png'});}
  await add(p,'C:C2');await fill(p,[2450,1950],100);assert.deepEqual(await m(),{wide:false,small:false,out:false});if(process.env.SHOT){await p.evaluate(()=>document.getElementById('vc-paylink-card').scrollIntoView({block:'center'}));await p.screenshot({path:process.env.SHOT+vp.width+'-2.png'});}
},{},vp);
(async()=>{let pass=0,fail=0;
  const L=tests.filter((t,i)=>(!process.env.ONLY||new RegExp(process.env.ONLY,'i').test(t.n))&&(PART.length<2||i%PART[1]===PART[0]-1));
  for(const t of L){try{await t.f();pass++;console.log('PASS',t.n);}catch(e){fail++;console.log('FAIL',t.n,'\n   ',e.message.split('\n').slice(0,12).join(' '));}}
  console.log(`\n${pass} passed, ${fail} failed`);process.exit(fail?1:0);})();
