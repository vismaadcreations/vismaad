// v15.32.0: every date that comes back from the Sheet as long text is put right in the sync. Made-up data only.
const {makeBackend,openApp,waitIdle}=require('./harness');const assert=require('assert');
const T0='2026-12-20T06:00:00.000Z',L=(m,d,w='Sat')=>`${w} ${m} ${String(d).padStart(2,'0')} 2026 00:00:00 GMT+0530 (India Standard Time)`;
const J=x=>JSON.parse(JSON.stringify(x)),row=r=>Object.fromEntries(Object.entries(r).map(([k,v])=>[k,v&&typeof v==='object'?JSON.stringify(v):String(v)]));
const sup={id:'S1',name:'Amrit Textiles',updatedAt:T0};
const bill=(id,date,o)=>Object.assign({id,supId:'S1',billNo:'NO-'+id,date,dueDate:'',amount:100,payments:[],updatedAt:T0},o||{});
const inv=(id,o)=>Object.assign({id,invNo:'INV-'+id,invDate:'2026-12-10',suitsTotal:1000,shipping:0,shippingCost:0,discount:0,grandTotal:1000,invoiceStatus:'Active',status:'Pending',isGST:false,custName:'Cust A',custPhone:'9000000001',custState:'Delhi',itemsArr:[{id:1,desc:'Pink Suit',qty:1,unitPrice:1000,costPrice:600}],updatedAt:T0},o||{});
const tests=[],run=(n,x,f)=>tests.push({n,f:async()=>{
  const be=makeBackend();be.sheets.Suppliers=[sup];for(const k in x.sh||{})be.sheets[k]=J(x.sh[k]);be.sheets.Invoices=J(x.inv||[]).map(row);
  const p=await openApp(be,{vc_sup:[sup],vc_inv:x.inv||[],...(x.seed||{})});if(x.vp)await p.setViewportSize(x.vp);await p.waitForTimeout(1200);await waitIdle(p,60000);
  try{await f(p,be);assert.deepEqual(p.errors,[]);}finally{await p.close2();}
}});
const page=p=>p.evaluate(()=>{_supOpen.add('S1');const d=document.createElement('div');d.innerHTML=_buildSuppliersPageHTML();return d.textContent;});
const B=[row(bill('1',L('Nov',23,'Mon'))),row(bill('2','2026-12-01',{dueDate:L('Dec',5)})),row(bill('3',L('Dec',12)))];
run('Supplier bills from another device: newest first, a late one says OVERDUE',{sh:{Bills:B}},async p=>{
  assert.deepEqual(await p.evaluate(()=>bills.map(b=>[b.id,b.date,b.dueDate])),[['1','2026-11-23',''],['2','2026-12-01','2026-12-05'],['3','2026-12-12','']]);
  const t=await page(p);const at=n=>t.lastIndexOf(n);assert(at('NO-3')>=0&&at('NO-3')<at('NO-2')&&at('NO-2')<at('NO-1'));assert.equal(t.split('OVERDUE').length-1,1);
  await p.reload();await p.waitForTimeout(1500);assert.equal((await page(p)).split('OVERDUE').length-1,1);});
run('Not yet due, or fully paid: no OVERDUE',{sh:{Bills:[row(bill('1','2026-12-01',{dueDate:L('Dec',31,'Thu').replace('2026','2099')})),row(bill('2','2026-12-01',{dueDate:L('Dec',5),payments:[{id:'p',amount:100,date:'2026-12-02'}]}))]}},async p=>assert.doesNotMatch(await page(p),/OVERDUE/));
run('Editing such a bill shows its dates in the form, so saving cannot blank them',{sh:{Bills:B}},async p=>{
  assert.deepEqual(await p.evaluate(()=>{openEditBill('2');return[document.getElementById('bill-date').value,document.getElementById('bill-due').value];}),['2026-12-01','2026-12-05']);});
run('A long date already saved on this device is put right; unreadable and empty dates are kept',{sh:{Bills:[row(bill('2','zzz',{dueDate:'soon'}))]},seed:{vc_bills:[bill('1',L('Dec',12))]}},async(p,be)=>{
  assert.deepEqual(await p.evaluate(()=>bills.map(b=>[b.id,b.date,b.dueDate]).sort()),[['1','2026-12-12',''],['2','zzz','soon']]);assert.equal(await p.evaluate(()=>bills.find(b=>b.id==='2').updatedAt),T0);});
run('Supplier payments and returns: ledger is in date order',{sh:{SupplierTxns:[{id:'t1',supplierId:'S1',type:'payment',amount:'10',date:L('Dec',12),updatedAt:T0},{id:'t2',supplierId:'S1',type:'credit',amount:'20',date:'2026-12-01',updatedAt:T0}].map(row)}},async p=>{
  assert.deepEqual(await p.evaluate(()=>supplierTxns.map(t=>t.date).sort()),['2026-12-01','2026-12-12']);
  const t=await p.evaluate(()=>{_supOpen.add('S1');_supTab.S1='ledger';const d=document.createElement('div');d.innerHTML=_buildSuppliersPageHTML();return d.textContent;});assert(t.indexOf('01-12-2026')<t.indexOf('12-12-2026'));});
const M=(d,o)=>Object.assign({id:'9000000001_followup_2026',phone:'9000000001',type:'followup',year:'2026',sentDate:d,name:'Cust A',updatedAt:T0},o||{});
const sent=p=>p.evaluate(()=>hasSentFollowupSinceLastOrder('9000000001','2026-12-10'));
run('Follow-up sent before the last order does not count as sent after it',{inv:[inv('A')],sh:{MessageLog:[M(L('Dec',1,'Tue'))]}},async p=>{assert.equal(await sent(p),false);assert.equal(await p.evaluate(()=>msgLog[0].sentDate),'2026-12-01');});
run('Follow-up sent on or after the last order still counts',{inv:[inv('A')],sh:{MessageLog:[M(L('Dec',10,'Thu'))]}},async p=>assert.equal(await sent(p),true));
run('A long follow-up date already on this device is put right, nothing re-sent to the Sheet',{inv:[inv('A')],sh:{MessageLog:[M(L('Dec',1,'Tue'))]},seed:{vc_msg_log:[M(L('Dec',1,'Tue'),{year:2026})]}},async(p,be)=>{
  assert.equal(await sent(p),false);assert.equal(await p.evaluate(()=>lsGet('vc_msg_log',[])[0].sentDate),'2026-12-01');assert.doesNotMatch(JSON.stringify(be.log.filter(l=>/write/i.test(l.action||''))),/MessageLog/);});
const PS=(d,u)=>[{id:'popup_state',reviewSeen:'[]',reviewSkipped:'{}',followupShownDate:d,updatedAt:u}];
const shown=p=>p.evaluate(()=>lsGet('vc_followup_shown_date',''));
run('Follow-up popup shown on another device is known by its date',{sh:{PopupState:PS(L('Dec',12),'2026-12-22T06:00:00.000Z')}},async p=>assert.match(await shown(p),/^2026-\d\d-\d\d$/));
run('An older shown date from another device does not replace a newer one here',{sh:{PopupState:PS(L('Aug',27,'Thu'),'2099-01-01T06:00:00.000Z')},seed:{vc_followup_shown_date:'2026-12-20',vc_fu_x:1}},async p=>assert((await shown(p))>='2026-12-20'&&/^2026-/.test(await shown(p))));
run('Dropship date saved as long text shows in the bill form; junk stays as it came',{inv:[inv('A',{itemsArr:[{id:1,desc:'Pink',qty:1,unitPrice:1000,costPrice:600,dsSupId:'S1',dsDate:L('Dec',12)},{id:2,desc:'x',qty:1,unitPrice:1,costPrice:1,dsSupId:'S1',dsDate:'zzz'}]})]},async p=>
  assert.deepEqual(await p.evaluate(()=>expandItems(invoices[0].itemsArr).map(i=>i.dsDate)),['2026-12-12','zzz']));
run('Marked-delivered date of a new bill is put right',{sh:{}},async p=>assert.deepEqual(await p.evaluate(l=>[l,'zzz',''].map(d=>parseInvoiceRow({id:'q',deliveredManualOn:d}).deliveredManualOn),L('Dec',12)),['2026-12-12','zzz','']));
run('Unsafe text in a date field never runs',{sh:{Bills:[row(bill('1','"><img src=x onerror="window.__x=1">',{dueDate:'"><img src=x onerror="window.__x=1">'}))]}},async p=>{
  assert.equal(await p.evaluate(async()=>{const d=document.createElement('div');d.innerHTML=_buildSuppliersPageHTML();document.body.append(d);await new Promise(r=>setTimeout(r,300));return(window.__x||0)+d.querySelectorAll('img').length;}),0);});
for(const [n,vp] of [['phone',{width:390,height:844}],['computer',{width:1366,height:768}]])run('Suppliers page fits on '+n,{sh:{Bills:B},vp},async p=>{
  await p.evaluate(()=>showSubPage('suppliers'));await p.waitForTimeout(300);assert(await p.evaluate(()=>document.documentElement.scrollWidth<=innerWidth));if(process.env.SHOT)await p.screenshot({path:process.env.SHOT+'/bills_'+n+'.png',fullPage:true});});
(async()=>{let bad=0;const [k,n]=(process.env.PART||'0/1').split('/').map(Number);for(const [i,t] of tests.entries()){if(i%n!==k%n||(process.env.ONLY&&!t.n.includes(process.env.ONLY)))continue;try{await t.f();console.log('PASS',t.n);}catch(e){bad++;console.log('FAIL',t.n,'\n   ',String(e.message).replace(/\s+/g,' ').slice(0,260));}}console.log(bad?bad+' failed':'ALL PASS');process.exit(bad?1:0);})();
