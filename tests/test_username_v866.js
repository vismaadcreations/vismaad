// WhatsApp customers who show only a username: Take payment, Payments page, linking, Send on WhatsApp, phone added later. Made-up data only.
const {makeBackend,openApp,waitIdle}=require('./harness');
const assert=require('assert');
const NOW=Date.now(),iso=ms=>new Date(ms).toISOString(),ago=m=>iso(NOW-m*6e4);
const PH={width:390,height:844},SM={width:320,height:640},LP={width:1366,height:768};
const U=i=>'6339123400'+String(i).padStart(2,'0');
const al=(i,amount,m,payer)=>({id:'U'+U(i),utr:U(i),amount,txnAt:ago(m),payer,src:'sms'});
const cl=(i,amount,m,x)=>({id:'C'+i,amount,price:Math.ceil(amount),createdAt:ago(m),phone:'',address:'',pin:'',status:'open',...x});
// 1 paid, username; 2 waiting, username; 3 waiting, phone; 4 waiting, nothing; 5 a payment with no sale
const data=()=>({claims:[cl(1,1849.97,60,{user:'@priya.k_22'}),cl(2,2249.94,50,{user:'@simi_suits'}),cl(3,1549.97,40,{phone:'+91 98765 00003'}),cl(4,999.96,30)],
  alerts:[al(1,1849.97,20,'SATNAM S'),al(5,1650,10,'RAVI KUMAR')],recs:[{id:'U'+U(1),utr:U(1),claimId:'C1'}]});
async function start(d=data(),vp=PH){
  const be=makeBackend();be.sheets.PayClaims=d.claims;be.sheets.PayRecs=d.recs;be.sheets.BankAlerts=d.alerts;
  const page=await openApp(be,{vc_pay_claims:d.claims,vc_pay_recs:d.recs,vc_bank_alerts:d.alerts,vc_s:{address:'A',phone:'9999999999',bizName:'T',upiId:'x@upi',upiName:'T'}});
  await page.setViewportSize(vp);await page.waitForTimeout(1200);await waitIdle(page,60000);
  await page.evaluate(()=>{window.__check=vcPayPromptCheck;vcPayPromptCheck=()=>{};checkReviewPopup=()=>{};_payCheckFresh=async()=>true;_payClipCan=()=>false;ensureQRLib=async()=>{};
    window.QRCode=function(b){const c=document.createElement('canvas');c.width=c.height=200;c.getContext('2d').fillRect(0,0,200,200);b.appendChild(c);};window.QRCode.CorrectLevel={M:0};
    window.__open=[];window.open=u=>{__open.push(u);return{};};
    document.querySelectorAll('.modal-bg.open').forEach(x=>x.classList.remove('open'));showSubPage('payments');});
  await page.waitForTimeout(300);page.be=be;return page;
}
const tests=[];const T=(n,f)=>tests.push({n,f});
const P=(n,f,d,vp)=>T(n,async()=>{const p=await start(d?d():undefined,vp);try{await f(p);assert.deepEqual(p.errors,[]);}finally{await p.close2();}});
const row=(p,a)=>p.locator('#vc-pay .pp-row',{hasText:a});
const menu=async(p,a)=>{await row(p,a).locator('.pp-more').click();await p.waitForSelector('#ui-sheet-bg');return p.$$eval('#ui-sheet-bg button',l=>l.map(b=>b.textContent));};
const pick=(p,t)=>p.locator('#ui-sheet-bg button',{hasText:t}).first().click();
const claim=(p,id)=>p.evaluate(id=>payClaims.find(c=>String(c.id)===id),id);
const newest=p=>p.evaluate(()=>payClaims[payClaims.length-1]);
const take=async(p,who,price='1500')=>{await p.evaluate(()=>vcPayOpenTake({noClip:true}));await p.fill('#vc-take-phone',who);await p.fill('#vc-take-price',price);await p.click('#vc-take-make');await p.waitForTimeout(400);};
const clip=(p,t)=>p.evaluate(t=>{_payClipCan=()=>true;Object.defineProperty(navigator,'clipboard',{configurable:true,value:{readText:async()=>t,writeText:async x=>{window.__copied=x;}}});},t);
const toastOf=p=>p.innerText('body');

// ── unit ──
P('Number, username or neither',async p=>{
  const r=await p.evaluate(()=>['','  ','@Priya.K_22','priya','\u202a@simi\u202c','98765 43210','+91 98765-43210','\u202a+44 7700 900123\u202c','Priya +91 98765 43210','a1',
    'priya sharma','.priya','priya.','pri..ya','98765O3210','x'.repeat(36),'1234','=cmd()','<img src=x>','priya99887766',null,'पrिya'].map(x=>{const w=payTakeWho(x);return w.bad?'bad':w.user||(w.phone?'#'+w.phone:'-');}));
  assert.deepEqual(r,['-','-','@priya.k_22','@priya','@simi','#9876543210','#919876543210','#447700900123','#919876543210','bad','bad','bad','bad','bad','bad','bad','bad','bad','bad','@priya99887766','-','bad']);
});
// ── Take payment ──
P('A username saves on the sale, no number; the box shows a full keyboard',async p=>{
  const n=await p.evaluate(()=>payClaims.length);await take(p,'@Neha.Fashion');const c=await newest(p);
  assert.equal(await p.evaluate(()=>payClaims.length),n+1);assert.equal(c.user,'@neha.fashion');assert.equal(c.phone,'');assert.ok(c.amount<=1500&&c.amount>1498);
  assert.equal(await p.getAttribute('#vc-take-phone','type'),'text');assert.ok(!(await p.getAttribute('#vc-take-phone','inputmode')));
  await p.waitForTimeout(1500);assert.equal(p.be.sheets.PayClaims.find(x=>x.id===c.id).user,'@neha.fashion');
});
P('A number still works as before, and saves no username',async p=>{await take(p,'98765 11111');const c=await newest(p);assert.equal(c.phone,'+91 98765 11111');assert.ok(!c.user);});
P('Empty box still makes a QR',async p=>{await take(p,'');const c=await newest(p);assert.equal(c.phone,'');assert.ok(!c.user);});
P('Neither a number nor a username: says so, no sale made',async p=>{const n=await p.evaluate(()=>payClaims.length);await take(p,'priya sharma');assert.equal(await p.evaluate(()=>payClaims.length),n);assert.match(await toastOf(p),/not a WhatsApp number or username/);});
P('Digits in a username never find another customer\'s address or coupon',async p=>{
  const r=await p.evaluate(()=>{invoices.push({id:'I1',invNo:'1',invDate:'2026-12-01',custName:'X',custPhone:'9876543210',custAddress:'Secret Street',custPin:'141001',status:'Active',items:[]});vcPayOpenTake({noClip:true});document.getElementById('vc-take-phone').value='priya9876543210';vcTakeAddrCheck();return[document.getElementById('vc-take-addr').value,_vcTakePhone()];});
  assert.deepEqual(r,['','']);
});
P('Paste button takes a copied username; the automatic fill never does',async p=>{
  await p.evaluate(()=>vcPayOpenTake({noClip:true}));await clip(p,' @Simi_Suits ');await p.click('#vc-take-paste');await p.waitForTimeout(150);
  assert.equal(await p.inputValue('#vc-take-phone'),'@simi_suits');
  assert.equal(await p.evaluate(()=>payClipAutoFill('hello','',[],Date.now())),'');
  await p.fill('#vc-take-phone','');await clip(p,'hello how are you');await p.click('#vc-take-paste');await p.waitForTimeout(150);assert.equal(await p.inputValue('#vc-take-phone'),'');
});
// ── Send on WhatsApp ──
P('Send on WhatsApp: the username\'s own chat opens with the message typed',async p=>{
  await take(p,'neha.fashion');await p.evaluate(()=>{window.__say=[];const t=toast;toast=(...a)=>{__say.push(String(a[0]));return t(...a);};window.ClipboardItem=function(){};Object.defineProperty(navigator,'clipboard',{configurable:true,value:{write:async()=>{}}});});await p.click('#vc-take-single >> text=Send on WhatsApp');const u=await p.evaluate(()=>__open[0]);
  assert.match(u,/^https:\/\/wa\.me\/neha\.fashion\?text=Please%20pay/);assert.match((await p.evaluate(()=>__say)).join('|'),/QR copied\. If WhatsApp asks, tap Open link/);
});
P('Send with a number goes straight to the chat; empty box asks for one',async p=>{
  await take(p,'98765 11111');await p.click('#vc-take-single >> text=Send on WhatsApp');assert.match(await p.evaluate(()=>__open[0]),/wa\.me\/919876511111\?/);
  await p.fill('#vc-take-phone','');await p.click('#vc-take-single >> text=Send on WhatsApp');assert.equal(await p.evaluate(()=>__open.length),1);assert.match(await toastOf(p),/number or username/);
});
P('Split QR: Send works for a username too',async p=>{
  await take(p,'neha.fashion','3000');await p.click('#vc-take-split');await p.waitForTimeout(400);await p.click('#vc-take-parts >> text=Send on WhatsApp');assert.match(await p.evaluate(()=>__open[0]),/wa\.me\/neha\.fashion\?text=/);
});
P('Number typed after the QR is made: both are kept',async p=>{
  await take(p,'neha.fashion');await p.fill('#vc-take-phone','98765 22222');await p.click('#vc-take-single >> text=Send on WhatsApp');const c=await newest(p);
  assert.equal(c.phone,'+91 98765 22222');assert.equal(c.user,'@neha.fashion');
});
P('Username typed after the QR is made is saved',async p=>{await take(p,'');await p.fill('#vc-take-phone','@late.one');await p.click('#vc-take-single >> text=Send on WhatsApp');assert.equal((await newest(p)).user,'@late.one');});
P('Opening the QR again shows the username; sharing copies it for WhatsApp search',async p=>{
  await clip(p,'');await row(p,'2,249.94').locator('button:has-text("QR")').click();assert.equal(await p.inputValue('#vc-take-phone'),'@simi_suits');
  await p.evaluate(()=>_payCopyTakeNumber());assert.equal(await p.evaluate(()=>window.__copied),'@simi_suits');
});
// ── Payments page ──
P('Username shows on waiting and received sales, in the "…" details, and search finds it',async p=>{
  assert.match(await row(p,'2,249.94').innerText(),/@simi_suits/);assert.match(await row(p,'1,849.97').innerText(),/Satnam S · @priya\.k_22/);
  await menu(p,'2,249.94');assert.match(await p.innerText('.ui-sheet-title'),/@simi_suits/);await p.click('.ui-sheet-cancel');
  for(const [q,a] of [['simi','2,249.94'],['@simi_suits','2,249.94'],['PRIYA.K','1,849.97']]){await p.fill('#pp-q',q);await p.waitForTimeout(250);const t=await p.innerText('#pp-found');assert.match(t,/1 found/,q);assert.ok(t.includes(a),q);}
});
P('Billed sale is found by username too',async p=>{await p.fill('#pp-q','priya.k');await p.waitForTimeout(250);assert.match(await p.innerText('#pp-found'),/1 found[\s\S]*Billed/i);},()=>{const d=data();Object.assign(d.claims[0],{invId:'I9',invNo:'9'});return d;});
P('Link to order: each sale says whose it is, and links to the one tapped',async p=>{
  await row(p,'1,650').locator('button:has-text("Link to order")').click();const o=(await p.$$eval('#ui-sheet-bg button',l=>l.map(b=>b.textContent))).join('|');
  assert.match(o,/2,249\.94[^|]*@simi_suits/);assert.match(o,/1,549\.97[^|]*98765 00003/);assert.match(o,/Add to:[^|]*@priya\.k_22/);
  await pick(p,'@simi_suits');assert.equal(await p.evaluate(u=>payRecs.find(r=>r.utr===u).claimId,U(5)),'C2');
});
P('Automatic matching by amount works for a username sale',async p=>{
  await p.evaluate(a=>{bankAlerts.push(a);vcPayAutoMatch();},al(6,2249.94,1,'X'));assert.equal(await p.evaluate(u=>(payRecs.find(r=>r.utr===u)||{}).claimId,U(6)),'C2');
});
P('Payment received window says whose payment it is',async p=>{
  await p.evaluate(()=>{_payPulledOnce=true;_payPromptBlocked=()=>false;__check();});const t=await p.innerText('#vc-pay-rcv-modal');assert.match(t,/@priya\.k_22/);assert.ok(!/No WhatsApp number/.test(t));
},()=>{const d=data();d.alerts.pop();return d;});
// ── on the bill ──
P('Choosing a payment on the bill: username in the row and in search, and on the linked card',async p=>{
  await p.evaluate(()=>{closeSubPage();showPage('invoice',document.getElementById('bnav-invoice'));vcFormMode('online');});
  await p.locator('#vc-paylink-card button',{hasText:'Link a received payment'}).click();await p.waitForSelector('.pk-row');
  const t=await p.locator('.pk-row',{hasText:'1,849.97'}).innerText();assert.match(t,/Satnam S · @priya\.k_22/);assert.ok(!/Ref/.test(t));
  await p.locator('.pk-row',{hasText:'1,849.97'}).click();assert.match(await p.innerText('#vc-paylink-card'),/@priya\.k_22/);assert.equal(await p.inputValue('#c-whatsapp'),'');
});
// ── phone added later ──
P('Add phone or username from "…" on a waiting and a received sale; the username stays',async p=>{
  for(const [a,id] of [['2,249.94','C2'],['1,849.97','C1']]){
    assert.ok((await menu(p,a)).some(x=>/Add phone or username/.test(x)));await pick(p,'Add phone or username');assert.equal(await p.evaluate(()=>document.activeElement.id),'vc-addr-phone');
    await p.fill('#vc-addr-phone','\u202a+91 98765 33333\u202c');await p.click('#vc-addr-modal >> text="Save"');const c=await claim(p,id);assert.equal(c.phone,'+91 98765 33333');assert.ok(c.user);
    const t=await row(p,a).innerText();assert.match(t,/98765 33333/);assert.match(t,/@/);assert.ok((await menu(p,a)).some(x=>/Change phone or username/.test(x)));assert.ok((await p.$$eval('#ui-sheet-bg button',l=>l.map(b=>b.textContent))).some(x=>/Open chat/.test(x)));await p.click('.ui-sheet-cancel');
  }
});
P('A wrong phone number is refused and nothing is saved',async p=>{
  await menu(p,'2,249.94');await pick(p,'Add phone or username');for(const x of ['12345','abc','98765O3210','@simi']){await p.fill('#vc-addr-phone',x);await p.click('#vc-addr-modal >> text="Save"');assert.ok(await p.isVisible('#vc-addr-modal.open'),x);}
  assert.equal((await claim(p,'C2')).phone,'');
});
P('Pasted address message fills the phone too; it is saved only on Save',async p=>{
  await menu(p,'2,249.94');await pick(p,'Add address');await clip(p,'Simi Kaur\nH No 12, Model Town\nLudhiana Punjab\n141002\nMob 98765 44444');await p.click('text=Paste customer\'s message');await p.waitForTimeout(200);
  assert.equal(await p.inputValue('#vc-addr-phone'),'+91 98765 44444');assert.match(await p.inputValue('#vc-addr-text'),/Model Town/);assert.equal((await claim(p,'C2')).phone,'');
  await p.click('#vc-addr-modal >> text="Save"');const c=await claim(p,'C2');assert.equal(c.phone,'+91 98765 44444');assert.equal(String(c.pin),'141002');
});
P('Only a number in the pasted message: the phone is filled',async p=>{
  await menu(p,'2,249.94');await pick(p,'Add phone or username');await clip(p,'98765 44444');await p.click('text=Paste customer\'s message');await p.waitForTimeout(200);assert.equal(await p.inputValue('#vc-addr-phone'),'+91 98765 44444');
});
P('Another number in the message never replaces the saved one; it is pointed out',async p=>{
  await menu(p,'1,549.97');await pick(p,'Add address');await clip(p,'Simi Kaur\nH No 12, Model Town\nLudhiana Punjab\n141002\nMob 98765 44444');await p.click('text=Paste customer\'s message');await p.waitForTimeout(200);
  assert.equal(await p.inputValue('#vc-addr-phone'),'+91 98765 00003');assert.match(await p.innerText('#vc-addr-note'),/98765 44444/);
});
P('Changing only the phone keeps a confirmed address confirmed',async p=>{
  await menu(p,'1,549.97');await pick(p,'Change phone or username');await p.fill('#vc-addr-phone','98765 55555');await p.click('#vc-addr-modal >> text="Save"');const c=await claim(p,'C3');assert.equal(c.phone,'+91 98765 55555');assert.ok(c.addrOkMs);
},()=>{const d=data();Object.assign(d.claims[2],{address:'H No 1, Street\nPatiala',pin:'147001',addrOkMs:NOW-6e4});return d;});
P('Username added from "…" to a waiting and a received sale that had none; WhatsApp does not open',async p=>{
  for(const [a,id] of [['999.96','C4'],['1,849.97','C1']]){
    await menu(p,a);await pick(p,'Add phone or username');await p.fill('#vc-addr-user',' New.Name_1 ');await p.click('#vc-addr-modal >> text="Save"');
    assert.equal((await claim(p,id)).user,'@new.name_1');assert.equal((await claim(p,id)).phone,'');assert.match(await row(p,a).innerText(),/@new\.name_1/);
  }
  assert.equal(await p.evaluate(()=>__open.length),0);
  await p.waitForTimeout(1500);assert.equal(p.be.sheets.PayClaims.find(x=>x.id==='C4').user,'@new.name_1');
},()=>{const d=data();delete d.claims[0].user;return d;});
P('Phone and username can be saved together; emptying the username removes only it',async p=>{
  await menu(p,'999.96');await pick(p,'Add phone or username');await p.fill('#vc-addr-user','@both');await p.fill('#vc-addr-phone','98765 66666');await p.click('#vc-addr-modal >> text="Save"');
  let c=await claim(p,'C4');assert.equal(c.user,'@both');assert.equal(c.phone,'+91 98765 66666');
  await menu(p,'999.96');await pick(p,'Change phone or username');assert.equal(await p.inputValue('#vc-addr-user'),'@both');await p.fill('#vc-addr-user','');await p.click('#vc-addr-modal >> text="Save"');
  c=await claim(p,'C4');assert.equal(c.user,'');assert.equal(c.phone,'+91 98765 66666');
});
P('A wrong username is refused and nothing is saved',async p=>{
  await menu(p,'999.96');await pick(p,'Add phone or username');for(const x of ['two words','<b>x</b>','98765 43210','a']){await p.fill('#vc-addr-user',x);await p.click('#vc-addr-modal >> text="Save"');assert.ok(await p.isVisible('#vc-addr-modal.open'),x);}
  assert.ok(!(await claim(p,'C4')).user);
});
P('Share QR saves a username or number typed after the QR was made; an empty box changes nothing',async p=>{
  await p.evaluate(()=>{window.__shared=0;Object.defineProperty(navigator,'share',{configurable:true,value:async()=>{__shared++;}});});
  await row(p,'999.96').locator('button:has-text("QR")').click();await p.waitForTimeout(300);await p.fill('#vc-take-phone','late_user');await p.click('#vc-take-single >> text=Share QR');
  assert.equal((await claim(p,'C4')).user,'@late_user');
  await p.fill('#vc-take-phone','98765 77777');await p.click('#vc-take-single >> text=Share QR');let c=await claim(p,'C4');assert.equal(c.phone,'+91 98765 77777');assert.equal(c.user,'@late_user');
  await p.fill('#vc-take-phone','');await p.click('#vc-take-single >> text=Share QR');c=await claim(p,'C4');assert.equal(c.phone,'+91 98765 77777');assert.equal(await p.evaluate(()=>__shared),3);
  await p.fill('#vc-take-phone','two words');await p.click('#vc-take-single >> text=Share QR');assert.equal(await p.evaluate(()=>__shared),3);assert.match(await toastOf(p),/not a WhatsApp number or username/);
});
P('Share all on a split QR saves it too',async p=>{
  await p.evaluate(()=>{Object.defineProperty(navigator,'share',{configurable:true,value:async()=>{}});});
  await take(p,'','3000');await p.click('#vc-take-split');await p.waitForTimeout(400);await p.fill('#vc-take-phone','@split.one');await p.click('#vc-take-parts >> text=Share all');assert.equal((await newest(p)).user,'@split.one');
});
// ── opening the chat (v15.76.0) ──
P('Chat address: number first, then username, then the chat list; bad saved data never gets into it',async p=>{
  const r=await p.evaluate(()=>[[{phone:'98765 00001',user:'@a.b_1'},'x y'],[{phone:'',user:'@A.b_1'},'x&y'],[{user:'@a.b_1'}],[{phone:'98765 00001'}],[{},'t'],[null,'t'],[{user:'evil.com/?a=<b>'},'t'],[{user:5,phone:'12'},'t']].map(a=>payWaChat(...a)));
  assert.deepEqual(r,['https://wa.me/919876500001?text=x%20y','https://wa.me/a.b_1?text=x%26y','https://wa.me/a.b_1','https://wa.me/919876500001','https://wa.me/?text=t','https://wa.me/?text=t','https://wa.me/?text=t','https://wa.me/?text=t']);
});
P('Open chat for a username: waiting and received; nothing typed, not counted as a reminder',async p=>{
  for(const [a,u,id] of [['2,249.94','simi_suits','C2'],['1,849.97','priya.k_22','C1']]){
    assert.ok((await menu(p,a)).some(x=>/Open chat/.test(x)),a);await pick(p,'Open chat');assert.equal(await p.evaluate(()=>__open.pop()),'https://wa.me/'+u);assert.ok(!(await claim(p,id)).remindedMs);
  }
});
P('Open chat for a number is as before; none when neither is saved',async p=>{
  await menu(p,'1,549.97');await pick(p,'Open chat');assert.equal(await p.evaluate(()=>__open.pop()),'https://wa.me/919876500003');assert.ok(!(await menu(p,'999.96')).some(x=>/Open chat/.test(x)));
});
P('Remind: username chat with the reminder typed; number and neither as before',async p=>{
  for(const [a,x] of [['2,249.94','simi_suits'],['1,549.97','919876500003'],['999.96','']]){await row(p,a).locator('button:has-text("Remind")').click();const u=await p.evaluate(()=>__open.pop());assert.ok(u.startsWith('https://wa.me/'+x+'?text=Hi%2C%20just'),u);}
  assert.ok((await claim(p,'C2')).remindedMs);
});
P('Confirm: username chat with the payment message typed',async p=>{
  await row(p,'1,849.97').locator('button:has-text("Confirm")').click();assert.match(await p.evaluate(()=>__open[0]),/wa\.me\/priya\.k_22\?text=Payment%20of/);assert.ok((await claim(p,'C1')).confirmedAt);
});
P('Payment received window: Send confirmation goes to the username\'s chat, no "choose chat"',async p=>{
  await p.evaluate(()=>{_payPulledOnce=true;_payPromptBlocked=()=>false;__check();});assert.ok(!/choose chat|find the chat/.test(await p.innerText('#vc-pay-rcv-modal')));await p.click('#vc-pay-rcv-send');assert.match(await p.evaluate(()=>__open[0]),/wa\.me\/priya\.k_22\?text=/);
},()=>{const d=data();d.alerts.pop();return d;});
// ── safety and sizes ──
P('Security: code planted as a username never shows or runs',async p=>{
  for(const q of ['','img']){await p.fill('#pp-q',q);await p.waitForTimeout(250);}await p.fill('#pp-q','');await p.waitForTimeout(250);
  await p.evaluate(()=>{vcPayReopen('C2');});await p.waitForTimeout(200);await p.evaluate(()=>vcPayCloseTake());
  await row(p,'1,650').locator('button:has-text("Link to order")').click();await p.waitForTimeout(200);
  assert.equal(await p.evaluate(()=>window.__x),undefined);assert.ok(!/onerror/.test(await p.innerText('body')));
},()=>{const d=data();d.claims.forEach(c=>c.user='<img src=x onerror=window.__x=1>');return d;});
P('Odd saved usernames (number, null, object) do not break the page',async p=>{assert.ok(!/undefined|NaN|\[object/.test(await p.innerText('#vc-pay')));assert.equal(await p.locator('#pp-wait .pp-row').count(),3);},()=>{const d=data();[5,null,{},true].forEach((u,i)=>d.claims[i].user=u);return d;});
for(const vp of [SM,PH,LP])P('Layout '+vp.width+'px: longest username fits, no sideways scroll',async p=>{
  const ok=s=>p.evaluate(s=>{const e=document.querySelector(s);return e.scrollWidth<=e.clientWidth+1;},s);
  assert.ok(await ok('#vc-pay'));const r=await row(p,'1,849.97').evaluate(e=>[...e.querySelectorAll('*')].every(x=>x.getBoundingClientRect().right<=innerWidth+1));assert.ok(r);
  await p.evaluate(()=>vcPayOpenTake({noClip:true}));assert.ok(await ok('#vc-take-modal .modal'));await p.evaluate(()=>{vcPayCloseTake();vcAddrEdit('C1');});assert.ok(await ok('#vc-addr-modal .modal'));
},()=>{const d=data();d.claims[0].user='@'+'w'.repeat(35);d.claims[0].phone='+91 98765 00001';d.alerts[0].payer='SATNAM SINGH HARBHAJAN SINGH RAMGARHIA';return d;},vp);
(async()=>{let pass=0,fail=0;const only=process.env.ONLY&&new RegExp(process.env.ONLY);
  for(const t of tests){if(only&&!only.test(t.n))continue;try{await t.f();pass++;console.log('PASS',t.n);}catch(e){fail++;console.log('FAIL',t.n,'\n   ',e.message.split('\n').slice(0,6).join(' '));}}
  console.log(`\n${pass} passed, ${fail} failed`);process.exit(fail?1:0);})();
