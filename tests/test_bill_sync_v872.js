// v15.73.0: a change on a bill reaches every device, is never wiped by another one, and hidden differences are shown.
// Made-up data only. Two pages share one fake sheet. OLD=1 with APP=<v15.72.0 file> shows the faults.
const {makeBackend,openApp,waitIdle,writtenIds}=require('./harness');const assert=require('assert');
const iso=ms=>new Date(ms).toISOString(),T0=iso(Date.now()-5*864e5+123),T1=iso(Date.now()-3*864e5+456),T2=iso(Date.now()-2*864e5+789);
const SUP={id:'ds_1',name:'Test Supplier',phone:'',gstin:'',address:'',updatedAt:T0};
const line=(x={})=>({desc:'Test Suit',unitPrice:1500,qty:1,prodNo:'',hsn:'540754',costPrice:700,...x});
const DS={dsSupId:'ds_1',dsSupName:'Test Supplier',dsDate:'2026-12-20',dsPaid:false,dsShipPaid:false};
const bill=(l={},x={})=>({id:'9001',invNo:'T-1',invDate:'2026-12-20',fy:'2026-27',custName:'Test Buyer',custPhone:'9000000001',custState:'Punjab',isIntra:true,isGST:false,suitsTotal:1500,grandTotal:1500,costPrice:700,shippingCost:50,shipping:0,discount:0,itemCount:1,itemsArr:Array.isArray(l)?l:[line(l)],status:'Pending',isShipped:false,invoiceStatus:'Active',dispatchMethod:'courier',notes:'',invUpdatedAt:T0,...x});
const row=b=>({...b,itemsArr:JSON.stringify(b.itemsArr)});
const L=b=>Array.isArray(b)?b:[b];
const open=async(be,b,seed={})=>{const p=await openApp(be,{vc_inv:L(b),vc_sup:[SUP],vc_ds_sup_fix:'x',vc_last_sync_time:Date.now()-3600e3,...seed});
  await p.evaluate(()=>{window.__t=[];const o=toast;toast=(m,...a)=>{__t.push(m);return o(m,...a);};});await p.waitForTimeout(900);await waitIdle(p,60000);return p;};
const idle=async p=>{await p.waitForTimeout(150);await waitIdle(p,60000);};
const sync=async p=>{await idle(p);await p.evaluate(()=>syncAll(true));await idle(p);};
const pick=i=>{const a=typeof i.itemsArr==='string'?JSON.parse(i.itemsArr):i.itemsArr,x=a[0];return{ds:x.dsSupId||'',paid:!!x.dsPaid,sp:!!x.dsShipPaid,cost:+x.costPrice,sc:+i.shippingCost||0,phone:String(i.custPhone||''),notes:String(i.notes||''),disc:+i.discount||0,total:+i.grandTotal};};
const get=(p,id='9001')=>p.evaluate(id=>invoices.find(i=>String(i.id)===id),id).then(pick);
const sheet=(be,id='9001')=>pick(be.sheets.Invoices.find(r=>String(r.id)===id));
const diffs=p=>p.evaluate(()=>Object.keys(_invDiff).length),wait=p=>p.evaluate(()=>Object.keys(_invBase).length);
const edit=(p,o,id='9001')=>p.evaluate(async([o,id])=>{_openEditInv(invoices.find(i=>String(i.id)===id));Object.entries(o).forEach(([k,v])=>{document.getElementById('edit-'+k).value=v;});await saveInvoiceEdit();},[o,id]);
const paid=(p,id='9001')=>p.evaluate(id=>cycleDSPaid(id,0),id);
const tests=[];const T=(n,f)=>tests.push({n,f});
const two=(n,o,f)=>T(n,async()=>{const be=makeBackend(o.be||{});be.sheets.Invoices=L(o.s||bill(DS)).map(row);be.sheets.Suppliers=[SUP];
  const [A,B]=await Promise.all([open(be,o.a||o.s||bill(DS),o.seedA),open(be,o.b||o.s||bill(DS),o.seedB)]);
  try{await f(A,B,be);assert.deepEqual([...A.errors,...B.errors],[]);}finally{await A.close2();await B.close2();}});
const one=(n,o,f)=>T(n,async()=>{const be=makeBackend(o.be||{});be.sheets.Invoices=L(o.s||bill(DS)).map(row);be.sheets.Suppliers=[SUP];const A=await open(be,o.a||o.s||bill(DS),o.seedA);
  try{await f(A,be);assert.deepEqual(A.errors,[]);}finally{await A.close2();}});
const all3=async(A,B,be,want)=>{for(const p of [A,B,A,B])await sync(p);const x=[await get(A),await get(B),sheet(be)];x.forEach((v,i)=>Object.entries(want).forEach(([k,w])=>assert.equal(v[k],w,['device A','device B','sheet'][i]+' '+k)));assert.deepEqual(x[0],x[2]);assert.deepEqual(x[1],x[2]);assert.equal(await wait(A)+await wait(B),0,'nothing left waiting');};

// ── unit: comparing and putting together ──
one('unit: the same value written another way is not a difference',{},async p=>{
  const r=await p.evaluate(()=>[['custPhone','09000000001',9000000001],['custPhone','+91 90000 00001','919000000001'],['grandTotal','1500.00',1500],['discount','',0],['invDate','2026-12-20','Sun Dec 20 2026 00:00:00 GMT+0530 (India Standard Time)'],['isShipped','false',''],['isShipped','TRUE',true],['notes',' a  b ','a b'],['payRefs','012345678901','12345678901'],['courierOverride','{"A":"dtdc"}',{A:'dtdc'}],['invoiceStatus','','Active'],['tracking',null,undefined],['cpnId','17984869500740004','17984869500740451']].filter(([k,a,b])=>_ivN(k,a)!==_ivN(k,b)).map(x=>x[0]));
  assert.deepEqual(r,[]);
  assert.deepEqual(await p.evaluate(()=>[['custPhone','1','2'],['notes','a','A'],['discount','1','1.5'],['isShipped','true','false']].filter(([k,a,b])=>_ivN(k,a)===_ivN(k,b))),[]);});
const M=(p,B,Lo,R,D,nw)=>p.evaluate(([B,L,R,D,nw])=>{const m=_ivMerge(B,L,R,D,nw);return{any:m.any,clash:m.clash,local:m.local,out:m.out};},[row(B),row(Lo),row(R),D?row(D):null,nw]);
one('unit: different details from two sides are both kept',{},async p=>{
  const m=await M(p,bill(DS),bill({...DS,dsPaid:true,dsPaidDate:'2026-12-24'}),bill(DS,{custPhone:'9000000002'}),null,true);
  assert.deepEqual(m.clash,[]);assert.equal(m.any,true);assert.deepEqual([pick(m.local).paid,pick(m.local).phone,pick(m.out).paid,pick(m.out).phone],[true,'9000000002',true,'9000000002']);});
one('unit: the same detail on both sides: the newer one, and it is named',{},async p=>{
  for(const nw of [true,false]){const m=await M(p,bill(DS),bill(DS,{custPhone:'9000000003'}),bill(DS,{custPhone:'9000000002'}),null,nw);assert.deepEqual(m.clash,['f:custPhone']);assert.equal(pick(m.out).phone,nw?'9000000003':'9000000002');}});
one('unit: discount here and shipping there never make a total that does not add up',{},async p=>{
  const m=await M(p,bill(DS),bill(DS,{discount:100,grandTotal:1400}),bill(DS,{shipping:80,grandTotal:1580}),null,true);assert.deepEqual([+m.out.discount,+m.out.shipping,+m.out.grandTotal],[100,0,1400]);assert.deepEqual(m.clash,['money']);});
one('unit: a cleared note stays cleared; a missing column in the sheet changes nothing',{},async p=>{
  const B=bill(DS,{notes:'x'}),R=row(bill(DS,{notes:'x',custPhone:'9000000002'}));delete R.payMode;const m=await p.evaluate(([B,L,R])=>_ivMerge(B,L,R,null,true).out,[row({...B,payMode:'COD'}),row({...B,notes:'',payMode:'COD'}),R]);
  assert.equal(m.notes,'');assert.equal(m.payMode,'COD');assert.equal(m.custPhone,'9000000002');});
one('unit: two suits, each device marks a different one paid: both marks stay',{},async p=>{
  const l=[line({...DS,desc:'A'}),line({...DS,desc:'B'})],P={dsPaid:true,dsPaidDate:'2026-12-24'};
  const m=await M(p,bill(l),bill([{...l[0],...P},l[1]]),bill([l[0],{...l[1],...P}]),null,true);assert.deepEqual(JSON.parse(m.out.itemsArr).map(x=>x.dsPaid),[true,true]);assert.deepEqual(m.clash,[]);});
one('unit: two payment references linked on two devices are both kept',{},async p=>{
  const m=await M(p,bill(DS),bill(DS,{payRefs:'111111111111'}),bill(DS,{payRefs:'222222222222'}),null,true);assert.deepEqual(m.out.payRefs.split(',').sort(),['111111111111','222222222222']);});
one('unit: suits changed on one side (one split in two) travel whole',{},async p=>{
  const l=[line({...DS,qty:2})];const m=await M(p,bill(l),bill([line({...DS,qty:1,splitKey:'k'}),line({qty:1,splitKey:'k'})]),bill(l,{notes:'n'}),null,true);assert.equal(JSON.parse(m.out.itemsArr).length,2);assert.equal(m.out.notes,'n');});
one('unit: broken data does not stop it',{},async p=>{
  await p.evaluate(()=>{_ivMerge({},{},{},null,true);_ivMerge({itemsArr:'x'},{itemsArr:null},{itemsArr:'[null,1]'},null,false);_ivDiffList({},{});_ivDiffList({itemsArr:'{'},{itemsArr:'[]',custName:null});});});

// ── two devices ──
two('paid mark on A; B, not synced yet, changes the phone: both stay everywhere',{},async(A,B,be)=>{
  await paid(A);await A.waitForTimeout(500);await edit(B,{phone:'9000000002'});await B.waitForTimeout(700);
  assert.deepEqual([sheet(be).paid,sheet(be).phone],[true,'9000000002'],'at once in the sheet');await all3(A,B,be,{paid:true,phone:'9000000002'});});
two('the same with a sheet script that does not check yet: the next sync still keeps B\'s phone',{be:{oldGs:true}},async(A,B,be)=>{
  await edit(B,{phone:'9000000002'});await B.waitForTimeout(500);await sync(A);await paid(A);await A.waitForTimeout(500);await all3(A,B,be,{paid:true,phone:'9000000002'});});
two('both offline, different details: both arrive',{},async(A,B,be)=>{
  be.opts.failIds=new Set(['9001']);await paid(A);await edit(B,{phone:'9000000002',notes:'call first'});await B.waitForTimeout(5500);be.opts.failIds=null;await all3(A,B,be,{paid:true,phone:'9000000002',notes:'call first'});});
two('both change the phone: the newer one stays and the owner is told',{},async(A,B,be)=>{
  await edit(A,{phone:'9000000003'});await A.waitForTimeout(500);await edit(B,{phone:'9000000002'});await B.waitForTimeout(1800);
  await B.waitForFunction(()=>_invTold.length&&__t.some(x=>/changed on two devices/.test(x)),null,{timeout:15000});const t=await B.evaluate(()=>[_invTold.length,_invTold[0]&&_invTold[0].what[0],__t.some(x=>/changed on two devices/.test(x)),document.getElementById('vc-diff-note').style.display]);
  assert.deepEqual(t,[1,'Phone: kept 9000000002, not 9000000003',true,'flex']);await all3(A,B,be,{phone:'9000000002'});});
two('older waiting change meets a newer one of the same detail: the newer stays',{},async(A,B,be)=>{
  be.opts.failIds=new Set(['9001']);await edit(B,{phone:'9000000002'});await B.waitForTimeout(5200);be.opts.failIds=null;await edit(A,{phone:'9000000003'});await A.waitForTimeout(500);await all3(A,B,be,{phone:'9000000003'});});
two('two changes within a second, the second not confirmed: it still arrives',{},async(A,B,be)=>{
  await paid(A);await A.waitForTimeout(250);be.opts.failIds=new Set(['9001']);await A.evaluate(()=>cycleDSShip('9001',0));await A.waitForTimeout(5500);be.opts.failIds=null;await all3(A,B,be,{paid:true,sp:true});
  assert.equal(await A.evaluate(()=>_invTold.length),0,'own changes are no clash');});
two('five quick changes on one device: no clash with itself, last one stays',{be:{delayMs:120}},async(A,B,be)=>{
  await A.evaluate(()=>{for(let i=0;i<5;i++){invoices[0].notes='n'+i;invoices[0].invUpdatedAt=new Date().toISOString();save();gsWriteConfirmed(SHEETS.invoices,flattenInvoice(invoices[0]));}});await A.waitForTimeout(2500);
  assert.equal(await A.evaluate(()=>_invTold.length),0);await all3(A,B,be,{notes:'n4'});});
for(const fail of [false,true])two('shipping cost for many bills together reaches the other device'+(fail?', also when the first save fails':''),{},async(A,B,be)=>{
  if(fail)be.opts.failIds=new Set(['9001']);
  await A.evaluate(()=>{getSelectedInvoices=()=>[invoices[0]];const i=document.getElementById('batch-ship-amount');i.value='90';applyBatchShipping();});await A.waitForTimeout(fail?5500:700);be.opts.failIds=null;await all3(A,B,be,{sc:90});});
two('a change made anywhere without a new change time is still sent and taken',{},async(A,B,be)=>{
  await A.evaluate(()=>{invoices[0].channel='Test';save();return gsWriteConfirmed(SHEETS.invoices,flattenInvoice(invoices[0]));});await sync(B);assert.equal(await B.evaluate(()=>invoices[0].channel),'Test');});
two('a device with a clock one hour behind: its change is taken by the other',{s:bill(DS,{invUpdatedAt:iso(Date.now()-60e3)})},async(A,B,be)=>{
  await A.evaluate(()=>{const R=Date;Date=class extends R{constructor(...a){if(a.length)super(...a);else super(R.now()-3600e3);}static now(){return R.now()-3600e3;}};});await edit(A,{phone:'9000000002'});await A.waitForTimeout(500);await sync(B);assert.equal((await get(B)).phone,'9000000002');});
two('many bills changed on both devices in one sync: all details meet',{s:[1,2,3,4,5,6,7,8].map(n=>bill(DS,{id:'90'+n,invNo:'T-'+n}))},async(A,B,be)=>{
  be.opts.failIds=new Set([1,2,3,4,5,6,7,8].map(n=>'90'+n));
  await A.evaluate(()=>{invoices.forEach(i=>{const a=expandItems(i.itemsArr);a[0].dsPaid=true;a[0].dsPaidDate='2026-12-24';i.itemsArr=a;i.invUpdatedAt=new Date().toISOString();});save();});
  await B.evaluate(()=>{invoices.forEach(i=>{i.notes='B';i.invUpdatedAt=new Date().toISOString();});save();});be.opts.failIds=null;
  for(const p of [A,B,A,B])await sync(p);for(let n=1;n<9;n++)for(const x of [await get(A,'90'+n),await get(B,'90'+n),sheet(be,'90'+n)])assert.deepEqual([x.paid,x.notes],[true,'B'],'bill '+n);});
two('a new bill made on A reaches B; a bill deleted on A goes on B',{},async(A,B,be)=>{
  await A.evaluate(b=>{invoices.push(b);save();return gsWriteConfirmed(SHEETS.invoices,flattenInvoice(b));},bill(DS,{id:'9100',invNo:'T-9',invUpdatedAt:iso(Date.now())}));await sync(B);assert.equal((await get(B,'9100')).paid,false);
  await A.evaluate(()=>{addDeletedId('9100');invoices=invoices.filter(i=>i.id!=='9100');save();});await sync(A);await sync(B);assert.equal(await B.evaluate(()=>invoices.length),1);assert.equal(await wait(B)+await diffs(B),0);});

// Random work on two devices with failing saves: at the end all three agree, and every detail holds the last thing typed on one of the devices.
for(const seed of [3,11,29,57])two('random work on two devices, run '+seed,{s:[1,2,3].map(n=>bill(DS,{id:'90'+n,invNo:'T-'+n}))},async(A,B,be)=>{
  let x=seed;const rnd=n=>{x=(x*48271)%2147483647;return x%n;},P=[A,B],last=[{},{}];
  const F=['notes','custPhone','channel','shippingCost','paid','ship'];
  for(let k=0;k<26;k++){const d=rnd(2),id='90'+(1+rnd(3)),f=F[rnd(F.length)],v=f==='paid'||f==='ship'?!!rnd(2):f==='custPhone'?'90000'+(10000+k):f==='shippingCost'?60+k:'v'+k,what=rnd(5);
    if(what===0){await sync(P[d]);continue;}if(what===1)be.opts.failIds=rnd(2)?new Set(['901','902','903']):null;
    await P[d].evaluate(([id,f,v])=>{const i=invoices.find(z=>String(z.id)===id);if(f==='paid'||f==='ship'){const a=expandItems(i.itemsArr);if(f==='paid'){a[0].dsPaid=v;a[0].dsPaidDate=v?'2026-12-24':'';}else{a[0].dsShipPaid=v;a[0].dsShipPaidDate=v?'2026-12-24':'';}i.itemsArr=a;}else i[f]=v;i.invUpdatedAt=new Date().toISOString();save();gsWriteConfirmed(SHEETS.invoices,flattenInvoice(i));},[id,f,v]);
    last[d][id+f]=v;await P[d].waitForTimeout(10+rnd(60));}
  be.opts.failIds=null;await A.waitForTimeout(5000);for(const p of [A,B,A,B,A,B])await sync(p);
  const all=await Promise.all(P.map(p=>p.evaluate(()=>invoices.map(i=>{const a=expandItems(i.itemsArr)[0];return{id:String(i.id),notes:i.notes||'',custPhone:String(i.custPhone),channel:i.channel||'',shippingCost:+i.shippingCost,paid:a.dsPaid===true,ship:a.dsShipPaid===true};}).sort((a,b)=>a.id<b.id?-1:1))));
  assert.deepEqual(all[0],all[1],'devices agree');be.sheets.Invoices.forEach(r=>{const a=all[0].find(z=>z.id===String(r.id)),s=pick(r);assert.deepEqual([s.paid,s.sp,s.phone,s.notes,s.sc],[a.paid,a.ship,a.custPhone,a.notes,a.shippingCost],'sheet agrees');});
  for(const b of all[0])for(const f of F){const c=last.map(l=>l[b.id+f]).filter(v=>v!==undefined);if(c.length)assert.ok(c.includes(b[f]),b.id+' '+f+' '+b[f]+' not in '+c);}
  assert.deepEqual([await wait(A),await wait(B),await diffs(A),await diffs(B)],[0,0,0,0]);});

// ── bills that already differ ──
const HID={a:bill(DS),b:bill(),s:bill()};
two('a dropship mark only A has: shown on A, nothing changes by itself on any side',HID,async(A,B,be)=>{
  for(const p of [A,B,A])await sync(p);assert.deepEqual([await diffs(A),await diffs(B)],[1,0]);assert.deepEqual([(await get(A)).ds,(await get(B)).ds,sheet(be).ds],['ds_1','','']);assert.ok(!writtenIds(be).includes('9001'));
  await A.evaluate(()=>{showPage('dash');vcDiffOpen();});const t=await A.evaluate(()=>[document.getElementById('vc-diff-note').innerText,document.getElementById('diff-body').innerText]);
  assert.match(t[0],/1 bill differs/);assert.match(t[1],/Dropship\s+Yes, Test Supplier\s+No/);});
two('"Keep this device\'s": the mark reaches the sheet and B',HID,async(A,B,be)=>{
  await A.evaluate(()=>vcDiffOpen());await A.click('#diff-body [data-k=here]');await A.waitForTimeout(700);assert.equal(sheet(be).ds,'ds_1');await all3(A,B,be,{ds:'ds_1'});assert.equal(await diffs(A),0);});
two('"Keep the Sheet\'s": the mark goes here, nothing is sent',HID,async(A,B,be)=>{
  await A.evaluate(()=>vcDiffOpen());await A.click('#diff-body [data-k=sheet]');await A.waitForTimeout(400);await all3(A,B,be,{ds:''});assert.equal(await diffs(A),0);assert.ok(!writtenIds(be).includes('9001'));});
two('A edits the phone of a bill that differs: only the phone goes up, the question stays',HID,async(A,B,be)=>{
  await edit(A,{phone:'9000000002'});await A.waitForTimeout(600);assert.deepEqual([sheet(be).ds,sheet(be).phone],['','9000000002']);for(const p of [A,B,A])await sync(p);
  assert.deepEqual([(await get(A)).ds,(await get(B)).ds,(await get(B)).phone,await diffs(A),await wait(A)],['ds_1','','9000000002',1,0]);
  await A.evaluate(()=>vcDiffOpen());await A.click('#diff-body [data-k=here]');await A.waitForTimeout(600);await all3(A,B,be,{ds:'ds_1',phone:'9000000002'});});
two('B edits a bill that differs on A: A takes the edit and still asks about the mark',HID,async(A,B,be)=>{
  await edit(B,{phone:'9000000002'});await B.waitForTimeout(600);await sync(A);assert.deepEqual([(await get(A)).ds,(await get(A)).phone,await diffs(A)],['ds_1','9000000002',1]);
  await A.evaluate(()=>vcDiffOpen());await A.click('#diff-body [data-k=sheet]');await A.waitForTimeout(300);await all3(A,B,be,{ds:'',phone:'9000000002'});});
two('both edit a bill that differs, A offline first: details meet, the question stays',HID,async(A,B,be)=>{
  be.opts.failIds=new Set(['9001']);await edit(A,{notes:'from A'});await A.waitForTimeout(5200);be.opts.failIds=null;await edit(B,{phone:'9000000002'});await B.waitForTimeout(500);for(const p of [A,B,A,B])await sync(p);
  assert.deepEqual([sheet(be).ds,sheet(be).notes,sheet(be).phone],['','from A','9000000002']);assert.deepEqual([(await get(A)).ds,(await get(A)).phone,(await get(B)).notes,await diffs(A),await wait(A)],['ds_1','9000000002','from A',1,0]);});
two('copy here is newer than the sheet but was never sent: shown, not silent',{a:bill({...DS,dsPaid:true},{invUpdatedAt:T1}),b:bill(DS),s:bill(DS)},async(A,B,be)=>{await sync(A);assert.equal(await diffs(A),1);assert.equal(sheet(be).paid,false);});
two('the one-time Rs 50 shipping never sends up a mark that only one device has',{a:bill(DS,{shippingCost:0}),b:bill({},{shippingCost:0}),s:bill({},{shippingCost:0}),seedA:{vc_ds_ship50:''}},async(A,B,be)=>{await sync(A);await sync(B);assert.deepEqual([sheet(be).ds,sheet(be).sc,await diffs(A)],['',0,1]);});
one('old bills with two rows in the sheet (newest first or last) are no difference',{a:bill(DS,{invUpdatedAt:T2}),s:[bill(DS,{invUpdatedAt:T2}),bill({},{invUpdatedAt:T0})]},async(p,be)=>{await sync(p);assert.equal(await diffs(p),0);be.sheets.Invoices.reverse();await sync(p);assert.equal(await diffs(p),0);assert.equal((await get(p)).ds,'ds_1');});
one('all at once: three bills, "All: the Sheet\'s" asks once',{a:[1,2,3].map(n=>bill(DS,{id:'90'+n,invNo:'T-'+n})),s:[1,2,3].map(n=>bill({},{id:'90'+n,invNo:'T-'+n}))},async p=>{
  assert.equal(await diffs(p),3);await p.evaluate(()=>vcDiffOpen());await p.click('[data-all=sheet]');await p.click('#confirm-modal-ok');for(let i=0;i<100&&await diffs(p);i++)await p.waitForTimeout(100);assert.equal(await diffs(p),0);assert.equal((await get(p,'902')).ds,'');});
one('waiting changes and open questions survive closing the app',{a:bill(DS),s:bill(),be:{failIds:new Set(['9001'])}},async(p,be)=>{
  await edit(p,{phone:'9000000002'});await p.waitForTimeout(300);await p.reload();await p.waitForTimeout(1200);await idle(p);assert.deepEqual([await diffs(p),await wait(p)],[1,1]);be.opts.failIds=null;await sync(p);assert.deepEqual([sheet(be).phone,sheet(be).ds,await wait(p)],['9000000002','',0]);});

// ── Edit bill window ──
const tick=(p,f)=>p.evaluate(f=>{const c=[...document.querySelectorAll('#edit-modal input[type=checkbox]')].find(c=>(c.getAttribute('onchange')||'').includes("'"+f+"'"));c.checked=!c.checked;c.dispatchEvent(new Event('change'));},f);
const openE=p=>p.evaluate(()=>_openEditInv(invoices[0]));
two('Suit paid and Shipping paid ticked, closed with ✕: nothing is kept anywhere',{},async(A,B,be)=>{
  await openE(A);await tick(A,'dsPaid');await tick(A,'dsShipPaid');await A.evaluate(()=>{save();});await A.click('#edit-modal .modal-close');await A.evaluate(()=>save());await all3(A,B,be,{paid:false,sp:false});await openE(A);assert.equal(await A.evaluate(()=>document.querySelectorAll('#edit-ds-items-list input:checked').length),1,'only the DS tick');});
two('ticked and saved: kept everywhere',{},async(A,B,be)=>{await openE(A);await tick(A,'dsPaid');await tick(A,'dsShipPaid');await A.evaluate(()=>saveInvoiceEdit());await A.waitForTimeout(500);await all3(A,B,be,{paid:true,sp:true});});
one('ticks are kept when another suit\'s DS tick saves at once',{s:bill([line({...DS,desc:'A'}),line({desc:'B'})])},async(p,be)=>{
  await openE(p);await tick(p,'dsPaid');await p.evaluate(()=>toggleEditDSItem('9001',1,true));await p.waitForTimeout(500);const a=JSON.parse(be.sheets.Invoices[0].itemsArr);assert.deepEqual([a[0].dsPaid,a[1].dsSupId],[true,'ds_1']);});
two('window open on A while B changes the phone: A\'s Save of a note keeps B\'s phone',{},async(A,B,be)=>{
  await openE(A);await edit(B,{phone:'9000000002'});await B.waitForTimeout(500);await sync(A);await A.evaluate(()=>{document.getElementById('edit-notes').value='hello';return saveInvoiceEdit();});await A.waitForTimeout(500);await all3(A,B,be,{phone:'9000000002',notes:'hello'});});

// ── security ──
one('security: code in names, notes and stored lists is shown as text and does not run',{a:bill(DS,{custName:'<img src=x onerror=window.__p=1>',notes:'<script>window.__p=1</script>'}),s:bill({},{notes:'<img src=x onerror=window.__p=1>',invNo:'"><b onclick=1>'})},async p=>{
  await p.evaluate(()=>{_invTold=[{no:'<img src=x onerror=window.__p=1>',name:'<b>',what:['<img src=x onerror=window.__p=1>'],at:'x'}];vcDiffNote();vcDiffOpen();});await p.waitForTimeout(400);
  assert.equal(await p.evaluate(()=>window.__p),undefined);assert.equal(await p.evaluate(()=>document.querySelectorAll('#diff-body img,#diff-body script').length),0);});
one('security: damaged saved lists do not stop the app',{seedA:{vc_inv_base:[1],vc_inv_diff:'x',vc_inv_told:{a:1}}},async(p,be)=>{await edit(p,{phone:'9000000002'});await p.waitForTimeout(500);assert.equal(sheet(be).phone,'9000000002');});
one('security: a wrong answer from the sheet (row of another bill) changes nothing here',{},async(p,be)=>{
  const w=be.write;be.write=(s,r,a,b)=>s==='Invoices'?{error:'conflict',conflict:true,row:{id:'1',custName:'Evil',invUpdatedAt:iso(Date.now()+1e6)}}:w(s,r,a,b);await edit(p,{phone:'9000000002'});await p.waitForTimeout(800);be.write=w;assert.equal(await p.evaluate(()=>invoices.length+invoices[0].custName),'1Test Buyer');await sync(p);assert.equal(sheet(be).phone,'9000000002');});
one('a sheet that always says "newer" cannot make the app try for ever',{},async(p,be)=>{
  let n=0;const w=be.write;be.write=(s,r,a,b)=>{if(s!=='Invoices')return w(s,r,a,b);n++;return{error:'conflict',conflict:true,row:{...be.sheets.Invoices[0],notes:'x'+n,invUpdatedAt:iso(Date.now()+n*1e6)}};};await edit(p,{phone:'9000000002'});await p.waitForTimeout(1500);assert.ok(n<8,'tries '+n);});
one('phone and laptop: the window fits, buttons are tall enough',{a:bill(DS,{custAddress:'House 12, a very long street name near the old market, Test Nagar'}),s:bill()},async p=>{
  for(const w of [320,390,1200]){await p.setViewportSize({width:w,height:800});await p.evaluate(()=>vcDiffOpen());await p.waitForTimeout(150);const r=await p.evaluate(()=>{const m=document.querySelector('#diff-modal .modal');return[m.scrollWidth-m.clientWidth,Math.min(...[...document.querySelectorAll('#diff-body button')].map(b=>b.getBoundingClientRect().height))];});assert.ok(r[0]<=1&&r[1]>=(w<768?44:32),w+' '+r);}
  if(process.env.SHOT){for(const w of [390,1200]){await p.setViewportSize({width:w,height:800});await p.screenshot({path:process.env.SHOT+'-'+w+'.png'});}await p.evaluate(()=>{vcDiffClose();showPage('dash');});await p.setViewportSize({width:390,height:800});await p.waitForTimeout(400);await p.screenshot({path:process.env.SHOT+'-home.png'});}});

(async()=>{const only=process.env.ONLY,l=tests.filter(t=>!only||t.n.includes(only));let pass=0,fail=0,i=0;
  await Promise.all(Array.from({length:Number(process.env.J)||3},async()=>{while(i<l.length){const t=l[i++];try{await t.f();pass++;console.log('PASS',t.n);}catch(e){fail++;console.log('FAIL',t.n,'\n   ',String(e.message).split('\n').slice(0,14).join(' | ').slice(0,600));}}}));
  console.log(`\n${pass} passed, ${fail} failed`);process.exit(fail?1:0);})();
