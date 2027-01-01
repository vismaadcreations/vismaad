// v15.27.0 One-time: Rs 50 courier cost per suit on dropship bills that have none. Logged, never repeated, real tariffs still replace it.
process.env.TZ='Asia/Kolkata';
const {makeBackend,openApp,waitIdle}=require('./harness');const assert=require('assert');
const T0='2026-12-20T05:00:00.000Z',S1={id:'S1',name:'Amrit Textiles',updatedAt:T0},S2={id:'S2',name:'Bala & Co',updatedAt:T0};
const it=o=>Object.assign({prodNo:'',desc:'Suit',hsn:'540754',qty:1,unitPrice:1000,costPrice:600},o||{});
const ds=o=>it(Object.assign({dsSupId:'S1',dsSupName:'Amrit Textiles',dsDate:'2026-06-20',dsPaid:false,dsPaidDate:'',dsUpfront:false,dsShipPaid:false},o||{}));
const inv=(id,items,o)=>Object.assign({id,invNo:'INV-'+id,invDate:'2026-06-20',grandTotal:1050,suitsTotal:1000,shipping:50,shippingCost:0,discount:0,invoiceStatus:'Active',custName:'Cust '+id,custState:'Punjab',dispatchMethod:'courier',tracking:'EE10000000'+(id.charCodeAt(0)%10)+'IN',notes:'keep',itemsArr:items,updatedAt:T0,invUpdatedAt:T0},o||{});
const INVS=()=>[inv('A',[ds()]),inv('B',[ds({qty:4})]),inv('C',[ds({qty:2}),it()]),inv('E',[ds()],{shippingCost:61.37}),inv('F',[ds()],{dispatchMethod:'hand',tracking:''}),inv('G',[ds()],{invoiceStatus:'Cancelled',tracking:''}),
  inv('H',[it()]),inv('I',[ds({dsShipPaid:true,dsShipPaidDate:'2026-07-01'})]),inv('J',[ds({dsSupId:'__pending__',dsSupName:''})]),inv('K',[ds()],{tracking:''}),inv('L',[ds()],{invDate:'2026-12-24'}),inv('M',[ds()],{shippingCost:'',invoiceStatus:'Returned'}),inv('N',[ds()],{invDate:'Sat Jun 20 2026 00:00:00 GMT+0530 (India Standard Time)'})];
const WANT={A:50,B:200,C:150,E:61.37,F:0,G:0,H:0,I:50,J:50,K:50,L:0,M:50,N:50};
const tests=[];const T=(n,f,o)=>tests.push({n,f,o:o||{}});
async function start(o){
  const l=(o.l||INVS)(),sup=o.sup||[S1],be=makeBackend();be.sheets.Invoices=JSON.parse(JSON.stringify(l));be.sheets.Suppliers=sup;
  const p=await openApp(be,Object.assign(o.empty?{}:{vc_inv:l,vc_sup:sup},{vc_ds_ship50:''}));
  return{p,be};
}
const ready=async p=>{await p.waitForTimeout(1500);await waitIdle(p,60000);await p.waitForTimeout(900);};
const costs=p=>p.evaluate(()=>Object.fromEntries(invoices.map(i=>[i.id,parseFloat(i.shippingCost)||0])));
const row=(be,id)=>be.sheets.Invoices.find(x=>x.id===id);
T('Only dropship bills with none get Rs 50 for each suit; the dropship part is Rs 50 a suit; nothing else changes',async(p,be)=>{
  const c=await costs(p);for(const k in WANT)assert.equal(c[k],WANT[k],k);
  const own=await p.evaluate(()=>Object.fromEntries(_dsRows(false).map(r=>[r.inv.id,[r.shipOwed,r.shipPaid,r.missShip]])));assert.deepEqual(own.C,[100,false,false],'2 dropship suits of 3');assert.deepEqual(own.I,[50,true,false]);assert.deepEqual(own.B,[200,false,false]);
  assert.equal(+row(be,'B').shippingCost,200);assert.ok(row(be,'B').invUpdatedAt>T0);assert.equal(row(be,'B').notes,'keep');assert.equal(+row(be,'B').grandTotal,1050);assert.equal(+row(be,'B').shipping,50);
  assert.equal(row(be,'E').invUpdatedAt,T0);assert.equal(row(be,'H').invUpdatedAt,T0);assert.equal(row(be,'L').invUpdatedAt,T0);
  const log=await p.evaluate(()=>VCX.log.get().filter(x=>x.field==='shippingCost').map(x=>[x.invNo,x.oldV,x.newV]).sort());
  assert.deepEqual(log,[['INV-A','0','50'],['INV-B','0','200'],['INV-C','0','150'],['INV-I','0','50'],['INV-J','0','50'],['INV-K','0','50'],['INV-M','','50'],['INV-N','0','50']]);
});
T('A phone that starts empty does the same',async(p,be)=>{const c=await costs(p);assert.equal(c.B,200);assert.equal(c.L,0);assert.equal(+row(be,'A').shippingCost,50);},{empty:true});
T('Once only: an amount cleared later stays clear, and a new bill is not filled',async p=>{
  await p.evaluate(()=>{const i=invoices.find(x=>x.id==='A');i.shippingCost=0;i.invUpdatedAt=new Date(Date.now()+60000).toISOString();invoices.push({...i,id:'Z',invNo:'INV-Z'});save();return syncAll();});await waitIdle(p,60000);
  const c=await costs(p);assert.equal(c.A,0);assert.equal(c.Z,0);
});
T('A device first opened after 31-Dec-2026 does nothing',async(p,be)=>{assert.equal((await costs(p)).A,0);assert.equal(row(be,'A').invUpdatedAt,T0);},{late:true});
T('A real India Post tariff that arrives later replaces the Rs 50',async p=>{
  const r=await p.evaluate(()=>{const t='CP123456785IN',i=invoices.find(x=>x.id==='A');i.tracking=t;trackingData[t]={tariff:'61.37',updatedAt:new Date().toISOString()};_vcIpApplyShipping(new Set([t]));return i.shippingCost;});assert.equal(r,61.37);
});
T('Security: hostile bills do not run or break the sync',async(p,be)=>{assert.equal(await p.evaluate(()=>window.__x),undefined);assert.equal((await costs(p))["');x"],50);assert.equal((await costs(p)).Q,0);},
  {l:()=>[inv("');x",[ds({qty:'junk'})],{invNo:'"><img src=x onerror="window.__x=1">'}),inv('Q',[],{itemsArr:'broken'}),inv('R',[null,5,ds()])]});
(async()=>{let p=0,f=0;const only=process.env.ONLY,run=async t=>{let x;try{x=await start(t.o);{await x.p.addInitScript(day=>{const R=Date,off=R.parse(day)-R.now();window.Date=class extends R{constructor(...a){if(a.length)super(...a);else super(R.now()+off);}static now(){return R.now()+off;}};},t.o.late?'2027-01-02T06:00:00Z':'2026-12-30T06:00:00Z'); // the fill ran only until 31-Dec-2026, so the day is set here
    x.be.sheets.Invoices=JSON.parse(JSON.stringify((t.o.l||INVS)()));await x.p.evaluate(()=>{sessionStorage.removeItem('_seeded');});await x.p.reload();}
  await ready(x.p);await t.f(x.p,x.be);assert.deepEqual(x.p.errors,[]);p++;console.log('PASS '+t.n);}catch(e){f++;console.log('FAIL '+t.n+'\n   '+String(e.message).slice(0,500));}finally{if(x)await x.p.close2();}};
  const q=tests.filter(t=>!only||t.n.includes(only));await Promise.all([0,1,2].map(async()=>{while(q.length)await run(q.shift());}));
  console.log(p+' passed, '+f+' failed');process.exit(f?1:0);})();
