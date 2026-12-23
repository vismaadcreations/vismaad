// v14.96.0: order slip prints straight from the tap (no wait), reprint updates the same open slip.
const {makeBackend,openApp,waitIdle}=require('./harness');
const assert=require('assert');
const S0={address:'Addr 1',phone:'9999999999',bizName:'T',upiId:'x@upi',upiName:'T',gstin:'03ABCDE1234F1Z5',gstEnabled:true};
const tests=[];const T=(n,f)=>tests.push({n,f});
async function start(s){
  const be=makeBackend();const page=await openApp(be,{vc_s:s||S0});
  await page.waitForTimeout(1500);await waitIdle(page,60000);
  await page.evaluate(()=>{window.__log=[];window.print=()=>__log.push('print');window.open=u=>{__log.push('open');return null;};
    showPage('invoice',document.getElementById('bnav-invoice'));vcFormMode('walk');
    items=[1,2,3,4].map(n=>({id:n,prodNo:String(100+n),desc:'Unstitched Suit',hsn:'540754',qty:1,unitPrice:1000,discType:'rs',discVal:''}));itemId=4;renderItems();recalc();
    document.getElementById('dispatch-method').value='walkin';vcSlipBtn();});
  return page;
}
const U=(n,f,s)=>T(n,async()=>{const p=await start(s);try{await f(p);assert.deepEqual(p.errors,[]);}finally{await p.close2();}});
// Print must start inside the tap: vcMakeOrderSlip() must have printed before it returns (no await before print).
U('Slip prints in the same tap (synchronously)',async p=>{
  const r=await p.evaluate(()=>{__log=[];vcMakeOrderSlip();return __log.slice();});
  assert.deepEqual(r,['print']);
});
U('Slip still has the payment QR picture',async p=>{
  const r=await p.evaluate(()=>{vcMakeOrderSlip();const im=document.querySelector('#print-area img[src^="data:image/png"]');return im?im.getAttribute('src').length:0;});
  assert.ok(r>500,'QR image present');
});
U('iPhone home-screen app: Safari opens in the same tap',async p=>{
  const r=await p.evaluate(()=>{window._vcUsePdf=()=>true;window._vcIsIosApp=()=>true;__log=[];vcMakeOrderSlip();return __log.slice();});
  assert.deepEqual(r,['open']);
});
U('Real button tap prints once',async p=>{
  await p.click('#order-slip-btn');await p.waitForTimeout(300);
  assert.deepEqual(await p.evaluate(()=>__log),['print']);
});
U('Reprint after adding a suit updates the same slip (no second open slip)',async p=>{
  const r=await p.evaluate(()=>{vcMakeOrderSlip();const id1=_vcActiveSlip;
    addItem();items[items.length-1].unitPrice=1200;recalc();vcMakeOrderSlip();
    const open=orderSlips.filter(s=>s.status==='open');
    return{n:open.length,same:String(open[0].id)===String(id1),k:open[0].itemsArr.length,total:open[0].total,
      card:document.getElementById('vc-slips-card').textContent};});
  assert.equal(r.n,1);assert.ok(r.same);assert.equal(r.k,5);assert.equal(r.total,5200);
  assert.ok(/Open Order Slips \(1\)/.test(r.card));
});
U('New bill after reset makes a new slip; old open slip kept',async p=>{
  const r=await p.evaluate(()=>{vcMakeOrderSlip();resetInvoiceForm();
    items=[{id:1,prodNo:'',desc:'Unstitched Suit',hsn:'540754',qty:1,unitPrice:900,discType:'rs',discVal:''}];itemId=1;renderItems();recalc();
    document.getElementById('dispatch-method').value='walkin';vcMakeOrderSlip();
    return orderSlips.filter(s=>s.status==='open').map(s=>s.total);});
  assert.deepEqual(r.sort(),[4000,900].sort());
});
U('Slip loaded with Bill, changed and reprinted: same slip updated',async p=>{
  const r=await p.evaluate(()=>{vcMakeOrderSlip();const id1=_vcActiveSlip;resetInvoiceForm();vcSlipLoad(String(id1));
    items[0].unitPrice=2000;recalc();vcMakeOrderSlip();
    return orderSlips.filter(s=>s.status==='open').map(s=>[String(s.id)===String(id1),s.total]);});
  assert.deepEqual(r,[[true,5000]]);
});
U('Dropped slip is not revived by a reprint',async p=>{
  const r=await p.evaluate(()=>{vcMakeOrderSlip();const id1=_vcActiveSlip;
    vcxStore('slip',{...orderSlips.find(s=>String(s.id)===String(id1)),status:'dropped'});
    vcMakeOrderSlip();return{d:orderSlips.find(s=>String(s.id)===String(id1)).status,open:orderSlips.filter(s=>s.status==='open').length,nw:String(_vcActiveSlip)!==String(id1)};});
  assert.deepEqual(r,{d:'dropped',open:1,nw:true});
});
U('No UPI ID: slip still prints in the tap, no QR',async p=>{
  const r=await p.evaluate(()=>{__log=[];vcMakeOrderSlip();return[__log.slice(),!!document.querySelector('#print-area img[src^="data:image/png"]')];});
  assert.deepEqual(r,[['print'],false]);
},Object.assign({},S0,{upiId:''}));
U('No suit with a price: nothing printed, no slip saved',async p=>{
  const r=await p.evaluate(()=>{items.forEach(i=>i.unitPrice=0);__log=[];vcMakeOrderSlip();return[__log.length,orderSlips.length];});
  assert.deepEqual(r,[0,0]);
});
U('Customer name with HTML is escaped on the slip',async p=>{
  const r=await p.evaluate(()=>{document.getElementById('c-name').value='<img src=x onerror=alert(1)>';vcMakeOrderSlip();return document.querySelector('#print-area img[src="x"]')===null;});
  assert.ok(r);
});
U('Bill footer has no folded-hands emoji',async p=>{
  const r=await p.evaluate(()=>buildInvoiceHTML({invNo:'X',invDate:today(),itemsArr:[{desc:'S',qty:1,unitPrice:100,hsn:'540754'}],grandTotal:100}));
  assert.ok(!r.includes('🙏'));assert.ok(r.includes('Thank you for shopping with Vismaad Creations'));
});
(async()=>{let f=0;for(const t of tests){try{await t.f();console.log('✅',t.n);}catch(e){f++;console.log('❌',t.n,'\n   ',e.message);}}console.log(`\n${tests.length-f}/${tests.length} passed`);process.exit(f?1:0);})();
