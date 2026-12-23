// v15.26.0: marking or un-marking dropship on a cancelled or returned bill moves no stock (it was already put back).
const {makeBackend,openApp,waitIdle}=require('./harness');const assert=require('assert');
const NOW=Date.now(),T0=new Date(NOW-36e5).toISOString(),D=T0.slice(0,10);
const it=o=>Object.assign({prodNo:12,desc:'Pink Suit',hsn:'540754',qty:2,unitPrice:1000,costPrice:600,discType:'rs',discVal:'',disc:0},o||{});
const ds=o=>it(Object.assign({dsSupId:'S1',dsSupName:'Amrit Textiles',dsDate:D,dsPaid:true,dsPaidDate:D,dsUpfront:false,dsShipPaid:false},o||{}));
const inv=(id,items,o)=>{const t=items.reduce((s,i)=>s+i.qty*i.unitPrice,0);return Object.assign({id,invNo:'INV-'+id,invDate:D,grandTotal:t,suitsTotal:t,shipping:0,shippingCost:0,discount:0,invoiceStatus:'Active',isGST:false,custName:'Cust '+id,custState:'Delhi',dispatchMethod:'indiapost',itemsArr:items,updatedAt:T0,invUpdatedAt:T0},o||{});};
const prod=o=>Object.assign({prodNo:12,name:'Pink Suit',qty:5,qtySold:4,qtyOriginal:9,sellPrice:1000,cost:600,linkedInvoices:['A'],updatedAt:T0},o||{});
const tests=[];
const run=(n,f,l,ps,vp)=>tests.push({n,f:async()=>{
  l=l||[inv('A',[it()])];ps=ps||[prod()];const sup=[{id:'S1',name:'Amrit Textiles',updatedAt:T0}];
  const be=makeBackend();be.sheets.Invoices=JSON.parse(JSON.stringify(l));be.sheets.Suppliers=sup;be.sheets.Inventory=JSON.parse(JSON.stringify(ps));
  const page=await openApp(be,{vc_inv:l,vc_sup:sup,vc_stk:ps});if(vp)await page.setViewportSize(vp);
  await page.waitForTimeout(1500);await waitIdle(page,60000);
  try{await f(page,be);assert.deepEqual(page.errors,[]);}finally{await page.close2();}
}});
const lines=(p,id='A')=>p.evaluate(id=>expandItems(invoices.find(i=>i.id===id).itemsArr).map(x=>x.qty+(x.dsSupId?' ds':' own')),id);
const stock=(p,n=12)=>p.evaluate(n=>{const x=inventory.find(p=>parseInt(p.prodNo)===n);return[parseInt(x.qty),parseInt(x.qtySold)];},n);
const open=(p,id='A')=>p.evaluate(id=>_openEditInv(invoices.find(i=>i.id===id)),id);
const boxes=p=>p.locator('#edit-ds-items-list label:has-text("DS") input');
const pick=async(p,t)=>{await p.locator('.ui-sheet-item',{hasText:t}).first().click();await p.waitForTimeout(150);};
const bill=(p,id='A')=>p.evaluate(id=>getInvHtml(invoices.find(i=>i.id===id)),id);

const status=async(p,st,o)=>{await p.evaluate(([st,o])=>_applyInvoiceStatus(invoices[0],st,o||undefined),[st,o]);await p.waitForTimeout(300);};
const links=p=>p.evaluate(()=>inventory[0].linkedInvoices);
for(const st of ['Cancelled','Returned'])run(st+' bill: tick and un-tick DS moves no stock, on this device or in the sheet',async(p,be)=>{
  await status(p,st);assert.deepEqual(await stock(p),[7,2]);
  await open(p);await boxes(p).nth(0).click();await pick(p,'All 2');
  assert.deepEqual(await lines(p),['2 ds']);assert.deepEqual(await stock(p),[7,2]);assert.deepEqual(await links(p),[]);
  await boxes(p).nth(0).click();await pick(p,'All 2');
  assert.deepEqual(await lines(p),['2 own']);assert.deepEqual(await stock(p),[7,2]);assert.deepEqual(await links(p),['A']);
  await p.waitForTimeout(500);assert.equal(parseInt(be.sheets.Inventory.find(x=>x.prodNo==12).qty),7);
});
run('Part dropship on a cancelled bill, then reactivated: only our piece leaves stock',async p=>{
  await status(p,'Cancelled');await open(p);await boxes(p).nth(0).click();await pick(p,'1 of 2');assert.deepEqual(await stock(p),[7,2]);
  await p.evaluate(()=>closeEditModal());await status(p,'Active');
  assert.deepEqual(await lines(p),['1 own','1 ds']);assert.deepEqual(await stock(p),[6,3]);
});
run('DS suit un-marked on a cancelled bill, then reactivated: it leaves stock once',async p=>{
  await status(p,'Cancelled');assert.deepEqual(await stock(p),[5,4]);await open(p);await boxes(p).nth(0).click();await pick(p,'All 2');
  assert.deepEqual(await stock(p),[5,4]);await p.evaluate(()=>closeEditModal());await status(p,'Active');assert.deepEqual(await stock(p),[3,6]);
},[inv('A',[ds()])]);
run('Bulk mark dropship: cancelled bill moves nothing, normal bill gives its pieces back',async p=>{
  await status(p,'Cancelled');assert.deepEqual(await stock(p),[7,2]);
  await p.evaluate(()=>_bulkDSRun(invoices.slice(),'Amrit Textiles',false));await p.waitForTimeout(300);
  assert.deepEqual(await lines(p,'A'),['2 ds']);assert.deepEqual(await lines(p,'B'),['1 ds']);assert.deepEqual(await stock(p),[8,1]);
},[inv('A',[it()]),inv('B',[it({qty:1})])]);
run('Cancelled with stock "kept as counted": DS on, reactivate, DS off never moves stock',async p=>{
  await status(p,'Cancelled',{restore:false});assert.deepEqual(await stock(p),[5,4]);
  await open(p);await boxes(p).nth(0).click();await pick(p,'All 2');assert.deepEqual(await stock(p),[5,4]);await p.evaluate(()=>closeEditModal());
  await status(p,'Active');await open(p);await boxes(p).nth(0).click();await pick(p,'All 2');assert.deepEqual(await stock(p),[5,4]);
});
run('Active bill still moves stock both ways; deleting a cancelled DS bill adds nothing',async p=>{
  await open(p);await boxes(p).nth(0).click();await pick(p,'All 2');assert.deepEqual(await stock(p),[7,2]);
  await boxes(p).nth(0).click();await pick(p,'All 2');assert.deepEqual(await stock(p),[5,4]);await p.evaluate(()=>closeEditModal());
  await status(p,'Cancelled');await p.evaluate(()=>toggleEditDSItem('A',0,true,undefined,2));await p.evaluate(()=>_doDeleteInvoice(invoices[0]));assert.deepEqual(await stock(p),[7,2]);
});
(async()=>{let bad=0;for(const t of tests){if(process.env.ONLY&&!t.n.includes(process.env.ONLY))continue;try{await t.f();console.log('PASS',t.n);}catch(e){bad++;console.log('FAIL',t.n,'\n   ',String(e.message).slice(0,500));}}console.log(bad?bad+' failed':'ALL PASS');process.exit(bad?1:0);})();
