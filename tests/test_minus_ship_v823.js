// v15.23.0: a minus courier cost is refused wherever it is typed (Edit bill, Bulk edit, new bill, one shipping amount for several bills).
const {makeBackend,openApp,waitIdle}=require('./harness');const assert=require('assert');
const T0=new Date(Date.now()-36e5).toISOString(),d=T0.slice(0,10);
const inv=(id,o)=>Object.assign({id,invNo:'INV-'+id,invDate:d,grandTotal:1050,suitsTotal:1000,shipping:50,shippingCost:40,discount:0,invoiceStatus:'Active',custName:'Cust '+id,custState:'Punjab',dispatchMethod:'indiapost',tracking:'CP100000001IN',notes:'old',updatedAt:T0,invUpdatedAt:T0,
  itemsArr:[{desc:'Suit',qty:1,unitPrice:1000,costPrice:600}]},o||{});
const tests=[];const T=(n,f,l)=>tests.push({n,f,l});
const get=(p,id)=>p.evaluate(id=>{const i=invoices.find(x=>x.id===id);return[i.shippingCost,i.notes,i.custName];},id);
const toastTxt=p=>p.evaluate(()=>document.body.innerText.includes("Shipping cost can't be minus"));
const edit=(p,id)=>p.evaluate(id=>_openEditInv(invoices.find(x=>x.id===id)),id);
const editOpen=p=>p.evaluate(()=>document.getElementById('edit-modal').classList.contains('open'));
T('Edit bill: minus is refused, nothing at all is saved, the box is ready to correct; then it saves',async(p,be)=>{
  for(const v of['-50','-0.01','-1e3']){
    await edit(p,'A');await p.fill('#edit-ship-cost',v);await p.fill('#edit-notes','new');await p.evaluate(()=>{document.activeElement.blur();return saveInvoiceEdit();});
    assert.deepEqual(await get(p,'A'),[40,'old','Cust A'],v);assert.equal(await editOpen(p),true);assert.equal(await p.evaluate(()=>document.activeElement.id),'edit-ship-cost');assert.ok(await toastTxt(p));
  }
  await p.fill('#edit-ship-cost','50');await p.evaluate(()=>saveInvoiceEdit());await p.waitForTimeout(500);
  assert.deepEqual(await get(p,'A'),[50,'new','Cust A']);assert.equal(await editOpen(p),false);assert.equal(+be.sheets.Invoices.find(x=>x.id==='A').shippingCost,50);
});
T('Edit bill: blank, 0 and paise are still fine',async p=>{
  for(const [v,w] of[['',0],['0',0],['88.55',88.55]]){await edit(p,'A');await p.fill('#edit-ship-cost',v);await p.evaluate(()=>saveInvoiceEdit());assert.equal((await get(p,'A'))[0],w);}
});
T('Bulk edit: one minus stops the whole save and names the bill; corrected, all save',async p=>{
  await p.evaluate(()=>showSubPage('bulkedit'));await p.waitForSelector('#be-shipcost-1',{state:'attached'});
  const i=await p.evaluate(()=>_beSorted().map(x=>x.id));const a=i.indexOf('A'),b=i.indexOf('B');
  const set=(k,v)=>p.evaluate(([k,v])=>{document.getElementById(k).value=v;},[k,v]);
  await set('be-notes-'+a,'n1');await set('be-shipcost-'+b,'-5');await p.evaluate(()=>saveBulkEdits());
  assert.equal((await get(p,'A'))[1],'old');assert.equal((await get(p,'B'))[0],40);assert.ok(await toastTxt(p));assert.match(await p.evaluate(()=>document.body.innerText),/minus[^\n]*INV-B/);
  await set('be-shipcost-'+b,'5');await p.evaluate(()=>saveBulkEdits());await p.waitForTimeout(300);
  assert.equal((await get(p,'A'))[1],'n1');assert.equal((await get(p,'B'))[0],5);
});
T('One shipping amount for several bills: minus is refused',async p=>{
  await p.evaluate(()=>{window.getSelectedInvoices=()=>invoices.slice();document.getElementById('batch-ship-amount').value='-60';applyBatchShipping();});
  assert.equal((await get(p,'A'))[0],40);assert.ok(await toastTxt(p));
  await p.evaluate(()=>{document.getElementById('batch-ship-amount').value='60';applyBatchShipping();});assert.equal((await get(p,'A'))[0],30);
});
T('New bill: minus is refused before a number is used',async p=>{
  const r=await p.evaluate(async()=>{showPage('invoice',document.getElementById('bnav-invoice'));const c=invCtr,n=invoices.length;
    vcFormMode('online');document.getElementById('dispatch-method').value='indiapost';document.getElementById('c-name').value='New';document.getElementById('c-state').value='Punjab';items[0].desc='Suit';items[0].unitPrice=1000;_invSyncedThisSession=true;S.gstin='03ABCDE1234F1Z5';
    document.getElementById('shipping-cost').value='-20';await generateInvoice();return[invoices.length-n,invCtr-c,document.activeElement.id];});
  assert.deepEqual(r,[0,0,'shipping-cost']);assert.ok(await toastTxt(p));
  // changed to a walk-in bill: the box is hidden, so the old minus is dropped instead of blocking the bill
  const w=await p.evaluate(async()=>{vcFormMode('walk');window.vcPayGate=async()=>false;await generateInvoice();return[!!document.getElementById('shipping-cost').offsetParent,document.getElementById('shipping-cost').value];});
  assert.deepEqual(w,[false,'0']);
});
(async()=>{let p=0,f=0;for(const t of tests){const l=[inv('A'),inv('B')],be=makeBackend();be.sheets.Invoices=JSON.parse(JSON.stringify(l));let pg;try{pg=await openApp(be,{vc_inv:l});await pg.waitForTimeout(1500);await waitIdle(pg,60000);await t.f(pg,be);assert.deepEqual(pg.errors,[]);p++;console.log('PASS '+t.n);}catch(e){f++;console.log('FAIL '+t.n+'\n   '+String(e.message).slice(0,400));}finally{if(pg)await pg.close2();}}console.log(p+' passed, '+f+' failed');process.exit(f?1:0);})();
