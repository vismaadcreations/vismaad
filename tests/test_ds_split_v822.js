// v15.22.0: same suit with Qty 2 or more on one line: some pieces dropship, the rest from stock. The customer's bill keeps one line.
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

run('Saved bill: tick DS on Qty 2 asks how many; 1 is dropship, 1 stays out of stock',async(p,be)=>{
  const before=await bill(p);await open(p);await boxes(p).nth(0).click();
  assert.deepEqual(await lines(p),['2 own']); // nothing happens before the answer
  await pick(p,'1 of 2');
  assert.deepEqual(await lines(p),['1 own','1 ds']);assert.deepEqual(await stock(p),[6,3]);
  assert.equal(await boxes(p).count(),2);assert.equal(await boxes(p).nth(0).isChecked(),false);assert.equal(await boxes(p).nth(1).isChecked(),true);
  assert.equal(await bill(p),before);                                       // the customer's bill is the same, letter for letter
  assert.deepEqual(await p.evaluate(()=>inventory[0].linkedInvoices),['A']); // still linked: one piece is ours
  // the only supplier is saved with the tick (v15.25.0; with two it is asked, see test_ds_nosup_v825.js), and it reaches the dues
  const sel=p.locator('#edit-ds-items-list select').first();assert.equal(await sel.inputValue(),'S1');await sel.selectOption('S1');
  await p.evaluate(()=>saveInvoiceEdit());await p.waitForTimeout(800);
  const r=await p.evaluate(()=>_dsRows().map(r=>[r.qty,r.suitCost,r.saleAmt]));assert.deepEqual(r,[[1,600,1000]]);
  const sh=be.sheets.Invoices.find(i=>i.id==='A');const a=JSON.parse(sh.itemsArr);assert.deepEqual(a.map(x=>x.qty),[1,1]);assert.ok(a[0].splitKey&&a[0].splitKey===a[1].splitKey);
  assert.equal(parseInt(be.sheets.Inventory.find(x=>x.prodNo==12).qty),6);
  assert.equal(await bill(p),before);
});
run('Saved bill: Cancel on the question changes nothing; "All 2" works as before',async p=>{
  await open(p);await boxes(p).nth(0).click();await p.locator('.ui-sheet-cancel').click();
  assert.deepEqual(await lines(p),['2 own']);assert.equal(await boxes(p).nth(0).isChecked(),false);assert.deepEqual(await stock(p),[5,4]);
  await boxes(p).nth(0).click();await pick(p,'All 2');
  assert.deepEqual(await lines(p),['2 ds']);assert.deepEqual(await stock(p),[7,2]);assert.deepEqual(await p.evaluate(()=>inventory[0].linkedInvoices),[]);
},null,null,{width:390,height:844});
run('Un-tick joins the pieces back to one line, stock as at the start',async p=>{
  await open(p);await boxes(p).nth(0).click();await pick(p,'1 of 2');await boxes(p).nth(1).click();await p.waitForTimeout(150);
  assert.deepEqual(await lines(p),['2 own']);assert.deepEqual(await stock(p),[5,4]);assert.deepEqual(await p.evaluate(()=>inventory[0].linkedInvoices),['A']);
});
run('Both pieces marked DS by mistake: un-tick 1; the paid mark of the other stays',async p=>{
  await open(p);await boxes(p).nth(0).click();await pick(p,'1 of 2');
  assert.deepEqual((await lines(p)).sort(),['1 ds','1 own']);assert.deepEqual(await stock(p),[4,5]);
  assert.deepEqual(await p.evaluate(()=>expandItems(invoices[0].itemsArr).map(x=>[!!x.dsSupId,!!x.dsPaid]).sort()),[[false,false],[true,true]]);
},[inv('A',[ds()])]);
run('Pieces waiting for stock go to dropship first; linked pieces are kept apart',async p=>{
  await open(p);await boxes(p).nth(0).click();await pick(p,'1 of 4');
  let s=await p.evaluate(()=>expandItems(invoices[0].itemsArr).map(x=>[x.qty,x.spill.map(z=>[z.prodNo,z.qty])]));
  assert.deepEqual(s,[[3,[[13,1]]],[1,[]]]);assert.deepEqual(await stock(p),[5,4]); // the waiting piece never left stock
  await boxes(p).nth(0).click();await pick(p,'All 3');
  assert.deepEqual(await stock(p),[7,2]);assert.deepEqual(await stock(p,13),[1,0]);
},[inv('A',[it({qty:4,spill:[{prodNo:0,await:true,variantId:'',qty:1},{prodNo:13,variantId:'',qty:1}]})])],[prod(),prod({prodNo:13,qty:0,qtySold:1,qtyOriginal:1,linkedInvoices:[]})]);
run('Colours: the piece goes back to its own colour',async p=>{
  await open(p);await boxes(p).nth(0).click();await pick(p,'1 of 2');
  assert.deepEqual(await p.evaluate(()=>inventory[0].variants.map(v=>v.qty)),[2,4]);
},[inv('A',[it({variantId:'v2',variantLabel:'Red'})])],[prod({variants:[{id:'v1',label:'Blue',qty:2,photos:[]},{id:'v2',label:'Red',qty:3,photos:[]}]})]);
run('Cancelling and deleting a part-dropship bill puts back only our piece',async p=>{
  await open(p);await boxes(p).nth(0).click();await pick(p,'1 of 2');await p.evaluate(()=>closeEditModal());
  await p.evaluate(()=>_doDeleteInvoice(invoices[0]));assert.deepEqual(await stock(p),[7,2]);
});
run('Typed but unsaved costs stay with the right suit',async p=>{
  await open(p);const c=()=>p.$$eval('#edit-line-costs input',e=>e.map(x=>x.value));
  await p.fill('#edit-line-costs input[data-ix="0"]','650');await p.fill('#edit-line-costs input[data-ix="1"]','300');
  await boxes(p).nth(0).click();await pick(p,'1 of 2');assert.deepEqual(await c(),['650','650','300']);
  await p.fill('#edit-line-costs input[data-ix="1"]','700');await p.evaluate(()=>saveInvoiceEdit());await p.waitForTimeout(500);
  assert.deepEqual(await p.evaluate(()=>[invoices[0].costPrice,expandItems(invoices[0].itemsArr).map(x=>x.costPrice)]),[1650,[650,700,300]]);
},[inv('A',[it(),it({prodNo:'',desc:'Blue Suit',qty:1,unitPrice:500,costPrice:200})])]);
run('Locked Tax Invoice with discounts: printed bill, GST figures, Sales Book and message unchanged',async p=>{
  const snap=()=>p.evaluate(()=>{const i=invoices[0],l=_gpInvLines(i);const o=[];window.open=u=>{o.push(u);};sharingInv=i;document.getElementById('share-phone-input').value='9999999999';shareInvoiceWhatsApp();
    return JSON.stringify([getInvHtml(i),l.lines,l.items.map(x=>[x.desc,x.qty,x.net]),sbInvoiceEntry(i),o,i.grandTotal,i.gstAmt,i.itemsSummary]);});
  const a=await snap();await open(p);await boxes(p).nth(0).click();await pick(p,'1 of 3');await boxes(p).nth(2).click();await pick(p,'2 of 3');
  assert.deepEqual(await lines(p),['2 own','1 ds','1 own','2 ds']);assert.equal(await snap(),a);
},[inv('A',[it({qty:3,unitPrice:999.99,discType:'rs',discVal:100,disc:100}),it({prodNo:12,desc:'Gold Suit',qty:3,unitPrice:333.33,discType:'pct',discVal:7,disc:70})],{isGST:true,invNo:'INV/2026-27/001',discount:170,grandTotal:3829.96,custState:'Punjab',isIntra:true})]);
run('Two separate lines of the same suit still print as two lines',async p=>{
  const n=await p.evaluate(()=>[vcOneLine(expandItems(invoices[0].itemsArr)).length,vcOneLine([null,{splitKey:'x'},7,{splitKey:'x',unitPrice:5}]).length,vcOneLine(null).length]);assert.deepEqual(n,[2,4,0]);
},[inv('A',[it({qty:1}),it({qty:1})])]);

const form=(p,o)=>p.evaluate(o=>{showPage('invoice');items=[Object.assign({id:1,prodNo:12,desc:'Pink Suit',hsn:'540754',qty:2,unitPrice:1000,costPrice:600,discType:'rs',discVal:'',afterPrice:''},o||{})];itemId=1;renderItems();},o);
const rows=p=>p.evaluate(()=>items.map(x=>x.qty+(isDS(x)?' ds':' own')+(x.discVal!==''&&x.discVal!=null?' '+x.discVal:'')));
run('New bill: DS button asks how many; discount is shared; un-mark joins back',async p=>{
  await form(p,{discVal:101});const t0=await p.evaluate(()=>formDiscParts().items);
  await p.evaluate(()=>toggleDSItem(1));await pick(p,'1 of 2');
  assert.deepEqual(await rows(p),['1 own 50.5','1 ds 50.5']);assert.equal(await p.evaluate(()=>formDiscParts().items),t0);
  await p.evaluate(()=>toggleDSItem(items[1].id));assert.deepEqual(await rows(p),['2 own 101']);
  await form(p,{afterPrice:900,discVal:300,qty:3});await p.evaluate(()=>toggleDSItem(1));await pick(p,'2 of 3');
  assert.deepEqual(await rows(p),['1 own 100','2 ds 200']);
  await form(p,{qty:1});await p.evaluate(()=>toggleDSItem(1));assert.deepEqual(await rows(p),['1 ds']); // one piece: no question
  assert.equal(await p.locator('.ui-sheet').count(),0);
});
run('New bill: only 1 in stock, 2 needed: "1 from stock + 1 dropship", saved with stock and bill right',async p=>{
  await form(p);await p.evaluate(()=>_oosCheckNow(1));await pick(p,'1 from stock + 1 dropship');
  assert.deepEqual(await rows(p),['1 own','1 ds']);
  await p.evaluate(()=>{updateItemDS(items[1].id,'dsSupId','S1');const s=(k,v)=>{document.getElementById(k).value=v;};s('c-name','New Cust');s('c-phone','9000000001');s('c-state','Delhi');s('c-address','X');s('c-pin','110001');});
  await p.evaluate(()=>{S.gstin='03AAAAA0000A1Z5';_invSyncedThisSession=true;window.vcPayGate=async()=>null;window.vcCpnGate=async()=>true;return generateInvoice();});await p.waitForTimeout(1500);
  const r=await p.evaluate(()=>{const i=invoices.find(x=>x.custName==='New Cust');return i&&[expandItems(i.itemsArr).map(x=>x.qty+(x.dsSupId?'ds':'own')),i.itemCount,i.itemsSummary,(getInvHtml(i).match(/Pink Suit/g)||[]).length,i.grandTotal-i.shipping];});
  assert.deepEqual(r,[['1own','1ds'],1,'Pink Suit x2 @₹1000',1,2000]);assert.deepEqual(await stock(p),[0,5]);
},[],[prod({qty:1,qtyOriginal:5,linkedInvoices:[]})]);
run('Bad input: silly numbers, wrong line, large quantity, unsafe names',async p=>{
  await p.evaluate(()=>{toggleEditDSItem('A',9,true);toggleEditDSItem('zz',0,true);toggleEditDSItem('A',0,true,undefined,-5);});
  assert.deepEqual(await lines(p),['59 own','1 ds']);
  await p.evaluate(()=>toggleEditDSItem('A',0,true,undefined,1e9));assert.deepEqual((await lines(p)),['59 ds','1 ds']);
  assert.equal(await p.evaluate(()=>window.__x),undefined);
  await open(p);await boxes(p).nth(0).click();assert.ok(await p.locator('.ui-sheet-item',{hasText:'All 59'}).isVisible());assert.equal(await p.evaluate(()=>window.__x),undefined);
},[inv('A',[it({qty:60,desc:'<img src=x onerror="window.__x=1">'})])]);
for(const [n,vp] of [['phone',{width:390,height:844}],['small phone',{width:320,height:568}],['computer',{width:1366,height:768}]])run('Layout on '+n+': question and split lines fit, long list scrolls',async p=>{
  const fit=()=>p.evaluate(()=>document.documentElement.scrollWidth<=innerWidth&&[...document.querySelectorAll('#edit-ds-items-list *,.ui-sheet *')].every(x=>x.getBoundingClientRect().right<=innerWidth+1));
  await open(p);await boxes(p).nth(1).click();assert.ok(await fit());
  await p.waitForTimeout(450); // the menu has finished sliding in
  await p.locator('.ui-sheet-item',{hasText:'All 25'}).scrollIntoViewIfNeeded();const b=await p.locator('.ui-sheet-item',{hasText:'All 25'}).boundingBox();assert.ok(b.y>=0&&b.y+b.height<=vp.height);
  await p.locator('.ui-sheet-cancel').click();await boxes(p).nth(0).click();await p.waitForTimeout(500);
  if(process.env.SHOTS)await p.screenshot({path:process.env.SHOTS+'/ask_'+n.replace(' ','_')+'.png'});
  await pick(p,'1 of 2');await p.locator('#edit-ds-items-list').scrollIntoViewIfNeeded();assert.ok(await fit());
  if(process.env.SHOTS){await p.waitForTimeout(500);await p.screenshot({path:process.env.SHOTS+'/split_'+n.replace(' ','_')+'.png'});}
},[inv('A',[it(),it({desc:'Gold Suit',qty:25})])],null,vp);
(async()=>{let bad=0;for(const t of tests){if(process.env.ONLY&&!t.n.includes(process.env.ONLY))continue;try{await t.f();console.log('PASS',t.n);}catch(e){bad++;console.log('FAIL',t.n,'\n   ',String(e.message).slice(0,500));}}console.log(bad?bad+' failed':'ALL PASS');process.exit(bad?1:0);})();
