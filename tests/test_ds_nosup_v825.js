// v15.25.0 Dropship suits with no supplier saved: filled once with the only supplier, a new tick saves it at once, the rest are listed in the report; both date formats filter.
process.env.TZ='Asia/Kolkata'; // the shop's clock
const {makeBackend,openApp,waitIdle}=require('./harness');const assert=require('assert');
const NOW=Date.now(),D=n=>new Date(NOW-n*864e5).toISOString().slice(0,10),T0=new Date(NOW-36e5).toISOString();
const it=o=>Object.assign({prodNo:'',desc:'Suit',hsn:'540754',qty:1,unitPrice:1000,costPrice:600},o||{});
const P=o=>it(Object.assign({dsSupId:'__pending__',dsSupName:'',dsDate:D(9),dsPaid:false,dsPaidDate:'',dsUpfront:false},o||{}));
const S1={id:'S1',name:'Amrit Textiles',updatedAt:T0},S2={id:'S2',name:'Bala & Co',updatedAt:T0};
const inv=(id,items,o)=>Object.assign({id,invNo:'INV-'+id,invDate:D(9),grandTotal:1050,suitsTotal:1000,shipping:50,shippingCost:40,discount:0,invoiceStatus:'Active',custName:'Cust '+id,custState:'Punjab',dispatchMethod:'indiapost',tracking:'CP100000001IN',notes:'keep',itemsArr:items,updatedAt:T0,invUpdatedAt:T0},o||{});
const INVS=()=>[inv('A',[P()]),inv('B',[P({qty:2,splitKey:'k1'}),it(),P({costPrice:200})]),inv('C',[P({dsSupId:'S2',dsSupName:'Bala & Co'})]),inv('E',[it()]),inv('F',[P()],{invoiceStatus:'Returned'})];
const tests=[];const T=(n,f,o)=>tests.push({n,f,o:o||{}});
async function start(o){
  const l=(o.l||INVS)(),sup=o.sup||[S1,S2],be=makeBackend();be.sheets.Invoices=JSON.parse(JSON.stringify(l));be.sheets.Suppliers=sup;
  const p=await openApp(be,o.empty?{}:{vc_inv:l,vc_sup:sup});if(o.vp)await p.setViewportSize(o.vp);await p.waitForTimeout(1500);await waitIdle(p,60000);await p.waitForTimeout(600);await p.evaluate(()=>{showSubPage('dsreport');_dsOpen=new Set(['paid','dues','all','void','filt']);renderDSReport();});return{p,be};
}
const line=(p,id,i)=>p.evaluate(([id,i])=>{const x=expandItems(invoices.find(v=>v.id===id).itemsArr)[i||0];return[x.dsSupId,x.dsSupName];},[id,i]);
const sheet=(be,id)=>{const r=be.sheets.Invoices.find(x=>x.id===id);return{r,a:typeof r.itemsArr==='string'?JSON.parse(r.itemsArr):r.itemsArr};};
const A=['S1','Amrit Textiles'],ONE={sup:[S1]};
T('One supplier: every suit with none gets it after the sync, reaches the sheet, unpaid, nothing else changed',async(p,be)=>{
  assert.deepEqual(await line(p,'A'),A);assert.deepEqual(await line(p,'B',0),A);assert.deepEqual(await line(p,'B',2),A);assert.deepEqual(await line(p,'F'),A);
  assert.deepEqual(await line(p,'B',1),['','']);assert.deepEqual(await line(p,'C'),['S2','Bala & Co'],'another supplier is left alone');assert.deepEqual(await line(p,'E'),['','']);
  const b=sheet(be,'B');assert.equal(b.a[0].dsSupId,'S1');assert.equal(b.a[0].splitKey,'k1');assert.equal(b.a[0].qty,2);assert.equal(b.a[0].costPrice,600);assert.equal(b.a[0].dsPaid,false);assert.equal(b.r.notes,'keep');assert.ok(b.r.invUpdatedAt>T0);
  assert.equal(sheet(be,'E').r.invUpdatedAt,T0);assert.equal(sheet(be,'C').r.invUpdatedAt,T0);
  const t=await p.evaluate(()=>_dsTotals(_dsRows()).S1);assert.equal(t.articles,4);assert.equal(t.suitDue,600+1200+200+600);assert.equal(await p.locator('#ds-nosup').count(),0);
},ONE);
T('A phone that starts empty does the same',async(p,be)=>{assert.deepEqual(await line(p,'A'),A);assert.equal(sheet(be,'A').a[0].dsSupId,'S1');},{sup:[S1],empty:true});
T('Runs once: a later sync does not touch bills again',async(p,be)=>{
  const t=sheet(be,'A').r.invUpdatedAt;await p.evaluate(()=>{const i=invoices.find(x=>x.id==='A');const a=expandItems(i.itemsArr);a[0].dsSupId='__pending__';a[0].dsSupName='';i.itemsArr=a;return syncAll();});await waitIdle(p,60000);
  assert.equal(sheet(be,'A').r.invUpdatedAt,t);assert.equal((await line(p,'A'))[0],'__pending__');
},ONE);
T('Two suppliers: nothing is guessed; all are listed with a count, whatever the filters',async(p,be)=>{
  assert.equal((await line(p,'A'))[0],'__pending__');assert.equal(sheet(be,'A').r.invUpdatedAt,T0);
  const c=p.locator('#ds-nosup');assert.match(await c.innerText(),/No supplier chosen \(4\)/);assert.match(await c.innerText(),/INV-F[\s\S]*Returned/);
  await p.evaluate(()=>{_dsDateTo='2020-01-01';_dsSupFilter='S2';renderDSReport();});assert.match(await c.innerText(),/\(4\)/);
  assert.equal(await c.count(),1);
});
T('Pick the supplier for one, then for all the rest',async(p,be)=>{
  assert.equal(await p.locator('#ds-nosup-save').isDisabled(),true);
  await p.check('[data-ds-nosup="A_0"] input');assert.equal(await p.locator('#ds-nosup-save').isDisabled(),true,'no supplier picked yet');
  await p.selectOption('#ds-nosup-pick','S2');await p.click('#ds-nosup-save');await p.waitForTimeout(600);
  assert.deepEqual(await line(p,'A'),['S2','Bala & Co']);assert.equal(sheet(be,'A').a[0].dsSupId,'S2');assert.match(await p.locator('#ds-nosup').innerText(),/\(3\)/);assert.equal((await line(p,'B'))[0],'__pending__');
  await p.click('#ds-nosup-all');await p.selectOption('#ds-nosup-pick','S1');await p.click('#ds-nosup-save');await p.waitForTimeout(600);
  assert.equal(await p.locator('#ds-nosup').count(),0);assert.deepEqual(await line(p,'B',2),A);assert.deepEqual(await line(p,'B',1),['','']);assert.deepEqual(await line(p,'F'),A);
});
T('New tick with one supplier saves it at once (Edit bill and new bill); blank choice is "not chosen", never "not dropship"',async(p,be)=>{
  await p.evaluate(()=>{_openEditInv(invoices.find(x=>x.id==='E'));toggleEditDSItem('E',0,true);});await p.waitForTimeout(500);
  assert.deepEqual(await line(p,'E'),A);assert.equal(sheet(be,'E').a[0].dsSupId,'S1');
  const r=await p.evaluate(()=>{closeEditModal();showPage('invoice');items[0].desc='X';items[0].unitPrice=5;toggleDSItem(items[0].id);const a=[items[0].dsSupId,items[0].dsSupName];updateItemDS(items[0].id,'dsSupId','','— Select Supplier —');return[a,items[0].dsSupId,items[0].dsSupName];});
  assert.deepEqual(r,[A,'__pending__','']);
  await p.evaluate(()=>{_openEditInv(invoices.find(x=>x.id==='E'));updateEditDSItem('E',0,'dsSupId','','— Select Supplier —');});assert.deepEqual(await line(p,'E'),A,'v15.73.0: waits for Save');await p.evaluate(()=>saveInvoiceEdit());assert.deepEqual(await line(p,'E'),['__pending__','']);
},ONE);
T('New tick with two suppliers asks for one',async p=>{await p.evaluate(()=>toggleEditDSItem('E',0,true));assert.deepEqual(await line(p,'E'),['__pending__','']);});
T('Dates saved as long text pass the From and To filters and sort with the rest',async p=>{
  const f=(a,b)=>p.evaluate(([a,b])=>{_dsDateFrom=a;_dsDateTo=b;return _dsRows().map(r=>r.inv.id+' '+r.dsDate).sort();},[a,b]);
  assert.deepEqual(await f('2026-06-01','2026-06-30'),['A 2026-06-11','B 2026-06-14','C 2026-06-20']);assert.deepEqual(await f('2026-06-12',''),['B 2026-06-14','C 2026-06-20']);assert.deepEqual(await f('','2026-06-13'),['A 2026-06-11']);
},{sup:[S1],l:()=>[inv('A',[P({dsSupId:'S1',dsDate:'Thu Jun 11 2026 00:00:00 GMT+0530 (India Standard Time)'})]),inv('B',[P({dsSupId:'S1',dsDate:''})],{invDate:'Sun Jun 14 2026 00:00:00 GMT+0530 (India Standard Time)'}),inv('C',[P({dsSupId:'S1',dsDate:'2026-06-20'})])]});
for(const [n,vp] of [['phone',{width:390,height:844}],['small phone',{width:320,height:640}],['computer',{width:1366,height:768}]])T('Layout on '+n,async p=>{
  const o=await p.evaluate(()=>[document.documentElement.scrollWidth-innerWidth,[...document.querySelectorAll('#ds-nosup *')].filter(x=>x.getBoundingClientRect().right>innerWidth+1).length]);assert.ok(o[0]<=0);assert.equal(o[1],0);
  if(process.env.SHOTS){await p.evaluate(()=>document.getElementById('ds-nosup').scrollIntoView({block:'center'}));await p.waitForTimeout(500);await p.screenshot({path:process.env.SHOTS+'/nosup_'+n.replace(' ','_')+'.png'});}
},{vp});
const X='"><img src=x onerror="window.__x=1">',Q="');window.__x=2;//\\";
T('Security: hostile ids, names and supplier text run nothing and still save',async p=>{
  await p.evaluate(()=>{window.__x=undefined;showSubPage('dsreport');_dsOpen=new Set(['paid','dues','all','void','filt']);renderDSReport();});await p.click('#ds-nosup-all');await p.selectOption('#ds-nosup-pick',{index:1});await p.click('#ds-nosup-save');await p.waitForTimeout(300);
  assert.equal(await p.locator('#ds-nosup').count(),0);assert.equal(await p.evaluate(()=>window.__x),undefined);assert.equal(await p.locator('#ds-report-content img').count(),0);
},{sup:[{id:X,name:X,updatedAt:T0},{id:Q,name:Q,updatedAt:T0}],l:()=>[inv(Q,[P({desc:X})],{invNo:X,custName:X}),inv("a_b'c",[P(),null,5])]});
(async()=>{let p=0,f=0;const only=process.env.ONLY;for(const t of tests){if(only&&!t.n.includes(only))continue;let x;try{x=await start(t.o);await t.f(x.p,x.be);assert.deepEqual(x.p.errors,[]);p++;console.log('PASS '+t.n);}catch(e){f++;console.log('FAIL '+t.n+'\n   '+String(e.message).slice(0,500));}finally{if(x)await x.p.close2();}}console.log(p+' passed, '+f+' failed');process.exit(f?1:0);})();
