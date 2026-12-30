// v15.68.0: bill date and WhatsApp number from the linked payment, note about a later bill, lists above the keyboard. Made-up data only.
const {makeBackend,openApp,waitIdle}=require('./harness');const assert=require('assert');
const PH={width:390,height:844},SM={width:320,height:640},LP={width:1366,height:768},X='"><img src=x onerror=window.hk=1>';
const NOW=Date.now(),ist=n=>new Date(NOW+198e5-n*864e5).toISOString().slice(0,10),loc=n=>{const d=new Date(NOW);d.setDate(d.getDate()-n);return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0');},at=n=>ist(n)+'T11:00:00+05:30',dmy=s=>s.split('-').reverse().join('-');
const U=i=>'63391234000'+i,T0=new Date(NOW-36e5).toISOString();
const SET={address:'Addr 1',phone:'9999999999',bizName:'Test Biz',gstin:'03ABCDE1234F1Z5',gstEnabled:true,gstStartDate:'2025-04-01',upiId:'x@upi',upiName:'T',updatedAt:T0};
const pay=(i,amt,n,phone,o={})=>({al:{id:'U'+U(i),utr:U(i),amount:amt,txnAt:o.at||at(n),payer:'P '+i,src:'sms'},cl:phone===undefined?null:{id:'C'+i,amount:amt,price:amt,createdAt:at(n+1),phone,address:o.address||'',pin:o.pin||'',user:o.user||'',status:'open'},rec:{id:'U'+U(i),utr:U(i),claimId:o.to||'C'+i}});
const I=(no,date,o)=>({id:'i'+no,invNo:no,invDate:date,isGST:true,invUpdatedAt:T0,createdAt:T0,custName:'Old Test',custState:'Punjab',items:[],itemsArr:[],grandTotal:1000,invoiceStatus:'Active',...o});
const STK=Array.from({length:14},(_,k)=>({prodNo:k+101,name:'Cotton Lawn '+(k+1),hsn:'520852',fabric:'',sellPrice:1450,cost:900,qty:3,qtyOriginal:5,dateAdded:'2026-01-01',variants:[],updatedAt:T0}));
const SUP=Array.from({length:12},(_,k)=>({id:'S'+k,name:k?'Test Fabrics '+k:'Amrit Textiles',gstin:k?'':'03ABCDE1234F1Z5',updatedAt:T0}));
const PAYS=[pay(1,1500,2,'+91 98765 00001'),pay(2,1600,0,'9876500002'),null,pay(4,1800,3,'9876500004',{address:'House 12, Model Town\nPh: 98765 00044',pin:'141001'})];
PAYS[2]=pay(3,1700,1,'',{user:'@asha.t'});
const tests=[];
async function start(vp=PH,o={}){
  const ps=o.pays||PAYS,d={c:ps.map(p=>p.cl).filter(Boolean),a:ps.map(p=>p.al),r:ps.filter(p=>p.cl||p.rec.claimId!=='C'+p.al.id).map(p=>p.rec)},be=makeBackend(),set={...SET,...o.set};
  Object.assign(be.sheets,{PayClaims:d.c,PayRecs:d.r,BankAlerts:d.a,Suppliers:o.sup||SUP,Inventory:STK.map(p=>({...p,variants:'[]'})),Settings:[{id:'settings',...set}]});
  const p=await openApp(be,{vc_s:set,vc_pay_claims:d.c,vc_pay_recs:d.r,vc_bank_alerts:d.a,vc_sup:o.sup||SUP,vc_stk:STK});
  await p.setViewportSize(vp);await p.waitForTimeout(1000);await waitIdle(p,60000);
  await p.evaluate(({inv,m})=>{vcPayPromptCheck=()=>{};checkReviewPopup=()=>{};document.querySelectorAll('.modal-bg.open').forEach(x=>x.classList.remove('open'));invoices=inv;save();showPage('invoice',document.getElementById('bnav-invoice'));vcFormMode(m);},{inv:o.inv||[],m:o.mode||'online'});
  p.be=be;return p;
}
const T=(n,f,o,vp)=>tests.push({n,f:async()=>{const p=await start(vp,o);try{await f(p);assert.deepEqual(p.errors,[]);assert.equal(await p.evaluate(()=>window.hk),undefined);}finally{await p.close2();}}});
const link=(p,i)=>p.evaluate(k=>vcPayLinkHere(k),'C:C'+i),v=(p,i)=>p.inputValue('#'+i),date=p=>v(p,'inv-date'),note=async p=>await p.isVisible('#vc-date-note')?p.innerText('#vc-date-note'):'';
const setDate=(p,d)=>p.evaluate(d=>{const e=document.getElementById('inv-date');e.value=d;e.dispatchEvent(new Event('input',{bubbles:true}));},d);
const T_=loc(0);
// ── 1 date ──
for(const mode of ['online','walk'])T('Date ('+mode+'): the payment\'s day; link removed = today; by hand stays',async p=>{
  assert.equal(await date(p),T_);await link(p,1);assert.equal(await date(p),ist(2));
  if(mode==='online')assert.match(await p.innerText('#vc-bill-txt'),/payment date/);else assert.match(await note(p),new RegExp('dated '+dmy(ist(2))+', the day of the payment'));
  assert.match(await p.textContent('#ui-invbar-lbl'),new RegExp(dmy(ist(2))));
  assert.ok(await v(p,'dispatch-date')>=T_,'the parcel is not sent in the past');
  await p.evaluate(()=>vcPayUnlinkBill());assert.equal(await date(p),T_);assert.equal(await note(p),'');
  await setDate(p,loc(5));await link(p,1);assert.equal(await date(p),loc(5));await p.evaluate(()=>vcPayUnlinkBill());assert.equal(await date(p),loc(5));
  await p.evaluate(()=>{vcFormMode(_vcWalk?'online':'walk');});assert.equal(await date(p),loc(5));
  await p.evaluate(()=>resetInvoiceForm());assert.equal(await date(p),T_);
},{mode});
T('Date: changing Walk-in/Online keeps the payment date; box emptied by hand fills again; paid today = no note',async p=>{
  await link(p,1);await p.evaluate(()=>vcFormMode('walk'));assert.equal(await date(p),ist(2));await p.evaluate(()=>vcFormMode('online'));assert.equal(await date(p),ist(2));
  await p.evaluate(()=>{const e=document.getElementById('inv-date');e.value='';vcInvDateTyped(e);vcInvDateLeft(e);});assert.equal(await date(p),ist(2));
  await link(p,2);assert.equal(await date(p),T_);assert.equal(await note(p),'');
});
T('Date: from Make bill on Payments; paid in parts = the last part; late evening is the Indian day',async p=>{
  await p.evaluate(()=>vcPayStartBill('C:C5'));assert.equal(await date(p),ist(1));
  await p.evaluate(()=>{vcTabNew();});assert.equal(await date(p),T_);
  await link(p,7);assert.equal(await date(p),ist(3)); // 20:00 UTC is 1:30 am the next day in India
},{pays:[pay(5,1000,4,'9876500005'),{...pay(6,500,1),rec:{id:'U'+U(6),utr:U(6),claimId:'C5'},cl:null},pay(7,900,4,'9876500007',{at:ist(4)+'T20:00:00.000Z'})]});
T('Date: customer tabs each keep their own, also after the app is opened again',async p=>{
  await p.fill('#c-name','A');await link(p,1);await p.evaluate(()=>vcTabNew());await p.fill('#c-phone','9876500099');assert.equal(await date(p),T_);await setDate(p,loc(6));
  const tabs=await p.evaluate(()=>{vcTabSaveNow();return _vcTabs.map(t=>t.id);});
  await p.evaluate(i=>vcTabSwitch(i),tabs[0]);assert.equal(await date(p),ist(2));await p.evaluate(i=>vcTabSwitch(i),tabs[1]);assert.equal(await date(p),loc(6));
  await p.evaluate(()=>vcTabsReset());assert.equal(await date(p),loc(6));await p.evaluate(i=>vcTabSwitch(i),tabs[0]);assert.equal(await date(p),ist(2));
});
T('Unit: day of the bill, GST pack sent, odd values',async p=>{
  const r=await p.evaluate(()=>[['2026-12-31','2027-01-02',''],['2026-12-31','2027-01-02','2026-11'],['2026-12-31','2027-01-02','2026-12'],['2026-11-30','2027-01-02','2026-12'],['2027-01-01','2027-01-02','2026-12'],['2027-02-01','2027-01-02',''],['','2027-01-02','2026-12'],[null,'2027-01-02',''],['<b>','2027-01-02','']].map(a=>{const x=vcPayBillDay(...a);return x.date+'|'+x.kept;}));
  assert.deepEqual(r,['2026-12-31|','2026-12-31|','2027-01-02|2026-12-31','2027-01-02|2026-11-30','2027-01-01|','2027-01-02|','2027-01-02|','2027-01-02|','2027-01-02|']);
});
T('GST pack of the payment\'s month marked sent: today\'s date, and the reason is shown',async p=>{
  await p.evaluate(()=>gpMarkSent(gpPrevMonth(today())));await link(p,8);assert.equal(await date(p),T_);assert.match(await note(p),/Paid on .* GST pack of .* marked as sent.*today's date/);
  await setDate(p,loc(40));assert.doesNotMatch(await note(p),/GST pack/);assert.equal(await date(p),loc(40));
},{pays:[pay(8,1500,40,'9876500008')]});
// ── 2 later bill ──
T('Later bill: note, message on linking, button; never blocks; same day and other kinds do not count',async p=>{
  await link(p,1);assert.match(await note(p),new RegExp('Bill INV/2026-27/090 is already dated '+dmy(loc(1))+'\\. This bill will be dated '+dmy(ist(2))));assert.match(await p.innerText('#toast,.toast'),/090 is already dated/);
  await p.click('#vc-date-note button');assert.equal(await date(p),loc(1));assert.equal(await note(p),'');
  await setDate(p,loc(2));await p.evaluate(()=>{invoices.forEach(i=>i.isGST=false);vcDateNote();});assert.equal(await note(p),'');
},{inv:[I('INV/2026-27/089',loc(1)),I('INV/2026-27/090',loc(1)),I('INV/2026-27/088',loc(2)),I('INV/2026-27/010',loc(9))]});
T('Later bill with a planted number or a broken date is only text',async p=>{
  await link(p,1);assert.ok((await note(p)).includes('<img'));assert.equal(await p.locator('#vc-date-note img').count(),0);
},{inv:[I(X,loc(1)),I('INV/2026-27/091',X),I('INV/2026-27/092','')]});
T('Whole way: bill saved with the payment\'s date, the note never stops it; the next bill starts today',async p=>{
  await p.fill('#c-name','Asha Test');await p.evaluate(()=>{document.getElementById('c-state').value='Punjab';items[0].unitPrice=1450;recalcAutoShipping();renderItems();});await link(p,1);
  await p.evaluate(()=>{_invSyncedThisSession=true;_payAsk=async()=>true;return generateInvoice();});
  const b=await p.evaluate(()=>{const i=invoices[invoices.length-1];return[i.invNo,i.invDate,i.custWhatsapp,i.grandTotal,_vcPayLink,document.getElementById('inv-date').value,document.getElementById('vc-date-note').style.display];});
  assert.deepEqual(b,['INV/2026-27/091',ist(2),'+91 98765 00001',1500,null,T_,'none']);
},{inv:[I('INV/2026-27/090',loc(1))]});
T('A bill of the old financial year made after 1 April takes the old year\'s next number',async p=>{
  const r=await p.evaluate(async()=>{
    const no=()=>document.getElementById('inv-no').value,e=document.getElementById('inv-date'),o=[];const y=parseInt(getFY(today())),old=(y-1)+'-'+String(y).slice(2);
    invoices=[{id:'a',invNo:'INV/'+old+'/300',invDate:(y)+'-03-30',isGST:true},{id:'b',invNo:'INV/'+getFY(today())+'/004',invDate:today(),isGST:true}];setInvNumber();o.push(no().split('/')[2]);
    e.value=y+'-03-31';vcInvDateTyped(e);o.push(no()==='INV/'+old+'/301');
    document.getElementById('c-name').value='A';document.getElementById('c-state').value='Punjab';items[0].unitPrice=900;_invSyncedThisSession=true;_payAsk=async()=>true;await generateInvoice();
    o.push(invoices[2].invNo==='INV/'+old+'/301',invoices[2].fy===old,no().split('/')[2],no().split('/')[1]===getFY(today()));return o;});
  assert.deepEqual(r,['005',true,true,true,'005',true]);
});
// ── 4 numbers ──
const nums=async p=>[await v(p,'c-phone'),await v(p,'c-whatsapp')];
for(const [n,ph,wa,want,ad] of [['both empty','','',['','+91 98765 00001']],['Phone has another','9876500077','',['9876500077','+91 98765 00001']],['Phone has the same','9876500001','',['9876500001','+91 98765 00001']],['WhatsApp has another','','9876500077',['9876500077','+91 98765 00001']],
  ['WhatsApp has another, Phone the same','+91 9876500001','9876500077',['9876500077','+91 98765 00001']],['both have others','9876500077','9876500088',['9876500077','+91 98765 00001'],/Phone 2: 9876500088/]])
  T('Numbers: '+n,async p=>{await p.evaluate(([a,b])=>{document.getElementById('c-phone').value=a;document.getElementById('c-whatsapp').value=b;},[ph,wa]);await link(p,1);assert.deepEqual(await nums(p),want);assert.match(await v(p,'c-address'),ad||/^$/);});
T('Numbers: from the payment\'s address, and typed straight into the address box',async p=>{
  await link(p,4);assert.deepEqual(await nums(p),['9876500044','+91 98765 00004']);assert.equal(await v(p,'c-address'),'House 12, Model Town');assert.equal(await v(p,'c-pin'),'141001');
  await p.evaluate(()=>resetInvoiceForm());await p.evaluate(()=>vcFormMode('online'));await link(p,1);
  await p.fill('#c-address','Flat 1203, Tower 5\nLudhiana 141001 98765-00055, alt no 9876500066');await p.locator('#c-address').blur();
  assert.deepEqual(await nums(p),['9876500055','+91 98765 00001']);const a=await v(p,'c-address');assert.match(a,/Flat 1203, Tower 5\nLudhiana 141001/);assert.doesNotMatch(a,/00055/);assert.match(a,/9876500066/);
});
T('Numbers: Paste Details shows and fills them the right way round, foreign too',async p=>{
  const paste=async t=>{await p.evaluate(t=>{openPasteModal();document.getElementById('paste-raw').value=t;parsePastedDetails();applyParsedDetails();},t);};
  await link(p,1);await paste('Asha Test\nHouse 12, Model Town\nLudhiana 141001\n98765 00001, 98765 00033');assert.deepEqual(await nums(p),['9876500033','+91 98765 00001']);assert.doesNotMatch(await v(p,'c-address'),/98765/);assert.equal(await v(p,'c-name'),'Asha Test');
  await p.evaluate(()=>{resetInvoiceForm();vcFormMode('online');});await link(p,1);await paste('Bina Test\nModel Town 141001\n+44 7889 171331');assert.match((await nums(p))[0],/\+44/);assert.equal((await nums(p))[1],'+91 98765 00001');
  await p.evaluate(()=>{resetInvoiceForm();vcFormMode('online');});await paste('Bina Test\nModel Town 141001\n98765 00011\n98765 00022');assert.deepEqual(await nums(p),['9876500011','9876500022']); // no payment linked: as before
});
T('Numbers: Walk-in uses its one box; going to Online puts it in WhatsApp; a username changes nothing',async p=>{
  await link(p,1);assert.deepEqual(await nums(p),['+91 98765 00001','']);await p.evaluate(()=>vcFormMode('online'));assert.equal((await nums(p))[1],'+91 98765 00001');
  await p.evaluate(()=>{resetInvoiceForm();document.getElementById('c-phone').value='9876500077';});await link(p,1);assert.deepEqual(await nums(p),['9876500077','']);
  await p.evaluate(()=>{resetInvoiceForm();vcFormMode('online');document.getElementById('c-whatsapp').value='9876500077';});await link(p,3);assert.deepEqual(await nums(p),['','9876500077']);
},{mode:'walk'});
T('Unit: a number is taken out of an address, nothing else is',async p=>{
  const r=await p.evaluate(()=>[['H 5, Town, Ph 98765 00002','9876500002'],['141001 +91-98765-00002','9876500002'],['Plot 19876500002','9876500002'],['(098765) 00002 near park','9876500002'],['Mobile: 9876500002\nStreet 4','9876500002'],['Nawa, 9876500002','9876500002'],['Town +44 7889 171331','+447889171331'],['Town','x'],['','9876500002']].map(a=>_addrDropPhone(...a)));
  assert.deepEqual(r,['H 5, Town','141001','Plot 19876500002','near park','Street 4','Nawa','Town','Town','']);
});
T('Address label: the same number written in two ways is shown once',async p=>{
  const h=await p.evaluate(()=>[_vlBox({phone:'9876500001',wa:'+91 98765 00001'},null,{}),_vlBox({phone:'9876500002',wa:'+91 98765 00001'},null,{})].map(x=>(x.match(/9876/g)||[]).length));assert.deepEqual(h,[1,2]);
});
// ── 3 lists and the keyboard ── (a fake keyboard: the visible part of the screen gets shorter)
const kb=(p,h)=>p.evaluate(h=>{const vv=visualViewport;Object.defineProperty(vv,'height',{configurable:true,get:()=>innerHeight-h});vv.dispatchEvent(new Event('resize'));},h);
const seen=(p,inp,box,h)=>p.evaluate(([i,b,h])=>{const a=document.querySelector(i).getBoundingClientRect(),l=document.querySelector(b).getBoundingClientRect(),f=innerHeight-h,x=document.elementFromPoint(a.left+20,a.top+a.height/2);return{inTop:a.top,lb:l.bottom,lh:l.height,free:f,clear:!!x&&(x.id===i.slice(1)),wide:document.documentElement.scrollWidth>innerWidth+1};},[inp,box,h]);
const ok=(m,min)=>{assert.ok(m.clear,'box is seen '+JSON.stringify(m));assert.ok(m.lb<=m.free+1,'list ends above the keyboard '+JSON.stringify(m));assert.ok(m.lh>=min,'list is tall enough '+JSON.stringify(m));assert.equal(m.wide,false);};
for(const [l,vp,h,min] of [['phone',PH,336,300],['small phone',SM,260,180],['laptop',LP,0,180]])for(const mode of ['online','walk'])T('Suit name list ('+l+', '+mode+'): first and third suit',async p=>{
  const ids=await p.evaluate(()=>{addItem();addItem();return items.map(i=>i.id);});
  for(const id of [ids[0],ids[2]]){
    if(!await p.locator('#iname-'+id).isVisible())await p.click('#vc-nsbtn-'+id);
    await p.click('#iname-'+id);if(h)await kb(p,h);await p.locator('#iname-'+id).pressSequentially('cotton');ok(await seen(p,'#iname-'+id,'#nsl-'+id,h),min);
    if(h){await kb(p,0);await kb(p,h);ok(await seen(p,'#iname-'+id,'#nsl-'+id,h),min);}
    if(process.env.SHOT)await p.screenshot({path:process.env.SHOT+l.replace(' ','')+'-'+mode+'.png'});
    await p.locator('#nsl-'+id+' .ns-item').nth(1).click();assert.equal(await v(p,'iprod-'+id),'102');if(h)await kb(p,0);
  }
},{mode},vp);
for(const [l,vp,h] of [['phone',PH,336],['small phone',SM,260],['laptop',LP,0]]){
  T('Supplier list in Import Supplier Bill ('+l+')',async p=>{
    await p.evaluate(()=>{showPage('inventory',document.getElementById('bnav-inventory'));let e=document.getElementById('sb-supplier');while(e){if(e.tagName==='DETAILS')e.open=true;if(e.style&&e.style.display==='none')e.style.display='block';e=e.parentElement;}sbInitForm();});
    await p.click('#sb-supplier');if(h)await kb(p,h);const B='.vc-supw:has(#sb-supplier) .ns-list';assert.equal(await p.locator(B+' button').count(),12);ok(await seen(p,'#sb-supplier',B,h),120);
    await p.locator('#sb-supplier').pressSequentially('amr');assert.equal(await p.locator(B+' button').count(),1);await p.click(B+' button');
    assert.equal(await v(p,'sb-supplier'),'Amrit Textiles');assert.equal(await v(p,'sb-gstin'),'03ABCDE1234F1Z5');assert.equal(await p.isVisible(B),false);
    await p.fill('#sb-supplier','New One');assert.equal(await p.isVisible(B),false);assert.equal(await v(p,'sb-supplier'),'New One');
  },{},vp);
  T('Supplier list in Mark as Dropshipped ('+l+')',async p=>{
    await p.evaluate(()=>{getSelectedInvoices=()=>invoices;bulkMarkDropshipped();});await p.waitForTimeout(400);await p.click('#bds-sup-input');if(h)await kb(p,h);await p.waitForTimeout(100);
    const B='.vc-supw:has(#bds-sup-input) .ns-list';ok(await seen(p,'#bds-sup-input',B,h),120);if(process.env.SHOT)await p.screenshot({path:process.env.SHOT+l.replace(' ','')+'-ds.png'});
    await p.locator(B+' button',{hasText:'Amrit'}).click();assert.equal(await v(p,'bds-sup-input'),'Amrit Textiles');assert.equal(await p.isVisible(B),false);
    assert.equal(await p.evaluate(()=>document.getElementById('confirm-modal').style.height),'');assert.ok(await p.isVisible('#confirm-modal-ok'));
  },{inv:[I('INV/2026-27/090',loc(1))]},vp);
}
T('Supplier list: a planted name is only text; Tab closes it',async p=>{
  await p.evaluate(()=>{getSelectedInvoices=()=>invoices;bulkMarkDropshipped();});await p.click('#bds-sup-input');const B='.vc-supw:has(#bds-sup-input) .ns-list';
  await p.click(B+' button');assert.equal(await v(p,'bds-sup-input'),X);await p.fill('#bds-sup-input','');assert.ok(await p.isVisible(B));await p.evaluate(()=>document.getElementById('confirm-modal-ok').focus());assert.equal(await p.isVisible(B),false);
},{sup:[{id:'S1',name:X,updatedAt:T0}],inv:[I('INV/2026-27/090',loc(1))]});
T('Bad input: very long and odd addresses are quick and harmless; a spoilt saved tab does not break the page',async p=>{
  await link(p,1);
  const ms=await p.evaluate(()=>{const t0=performance.now();for(const t of [' '.repeat(20000)+'9876500055',('9876500055 ph '+' ,-'.repeat(8000)),'9'.repeat(20000),'\u202a+91 98765 00055\u202c<script>hk=1</script>','ph '.repeat(9000)+'9876500055'+' '.repeat(9000)+'x']){document.getElementById('c-address').value=t;document.getElementById('c-phone').value='';vcPayAddrNums();}return performance.now()-t0;});assert.ok(ms<1500,'took '+ms);
  assert.equal(await date(p),ist(2));
  await p.evaluate(()=>{localStorage.setItem('vc_cust_tabs',JSON.stringify({active:'a',tabs:[{id:'a',n:1,snap:{walk:true,dateHand:'<b>',f:{'inv-date':'<img>'},items:[],payLink:{key:{},utrs:5,paid:'x'}}}]}));vcTabsReset();});assert.equal(await date(p),T_);
  await p.evaluate(()=>{localStorage.setItem('vc_review_skipped',JSON.stringify({'gstpack:<img>':1,'gstpack:9999-99':1}));vcxStore('payc',{id:'C1',phone:'<img src=x onerror=hk=1>'});resetInvoiceForm();vcFormMode('online');});await link(p,1);assert.deepEqual(await nums(p),['','']);
  await p.evaluate(()=>{vcUseDate('x');vcUseDate("');hk=1;//");});
});
(async()=>{let bad=0;const re=process.env.ONLY?new RegExp(process.env.ONLY):null,[k,n]=(process.env.PART||'1/1').split('/').map(Number);let i=0;
  const mine=tests.filter((t,x)=>(!re||re.test(t.n))&&x%n===k-1);
  for(const t of mine){try{await t.f();console.log('PASS',t.n);}catch(e){bad++;console.log('FAIL',t.n,'\n   ',String(e.message).slice(0,700));}}
  console.log(bad?bad+' of '+mine.length+' FAILED':'ALL '+mine.length+' PASSED');process.exit(bad?1:0);})();
