// v15.84.0: Inventory, edit a product, "Sold To": an offline or hand-given bill shows no shipping word; an online one that is not sent says "Not shipped yet". Made-up data only.
const {makeBackend,openApp,waitIdle}=require('./harness');const assert=require('assert');
const T0=new Date(Date.now()-36e5).toISOString();
const STK=[{prodNo:7,name:'Lawn Seven',hsn:'520852',fabric:'',sellPrice:1500,cost:900,qty:3,qtyOriginal:20,qtySold:14,dateAdded:'2026-11-01',variants:[],updatedAt:T0}];
const B=(n,o)=>({id:String(5000+n),invNo:'INV/2026-27/9'+String(n).padStart(2,'0'),invDate:'2026-12-19',custName:'Test Buyer '+n,custPhone:'90000000'+String(n).padStart(2,'0'),grandTotal:1500+n,itemsArr:[{prodNo:7,name:'Lawn Seven',qty:1,price:1500+n}],channel:'WhatsApp',dispatchMethod:'indiapost',tracking:'',isShipped:false,status:'Pending',invoiceStatus:'Active',invUpdatedAt:T0,...o});
const OFF='',NOT='Not shipped yet',SH='Shipped';
const CASES=[
 ['offline, walk-in',{channel:'Offline',dispatchMethod:'walkin'},OFF],
 ['offline, no dispatch chosen',{channel:'Offline',dispatchMethod:''},OFF],
 ['offline, sent by post and marked shipped',{channel:'Offline',isShipped:true,status:'Shipped'},SH],
 ['online, not sent',{},NOT],
 ['online, "false" as text from the sheet',{isShipped:'false'},NOT],
 ['online, shipped',{isShipped:true,status:'Shipped'},SH],
 ['online, "true" as text from the sheet',{isShipped:'true',status:'Shipped'},SH],
 ['online, hand delivery',{dispatchMethod:'hand'},OFF],
 ['online, collected in person',{dispatchMethod:'walkin'},OFF],
 ['online, marked delivered by hand on the bill',{deliveredManual:true},SH],
 ['online, has a tracking number',{tracking:'EX000000001IN'},SH],
 ['online, cancelled before it was sent',{invoiceStatus:'Cancelled'},OFF],
 ['online, returned after it was sent',{invoiceStatus:'Returned',isShipped:true,status:'Shipped'},SH],
 ['old bill, channel in the old field',{channel:undefined,saleChannel:'Offline',dispatchMethod:''},OFF]];
const INV=CASES.map(([,o],i)=>B(i+1,o));
(async()=>{let bad=0;const ck=(n,f)=>{try{f();console.log('PASS '+n)}catch(e){bad++;console.log('FAIL '+n+'\n     '+String(e.message).split('\n').slice(0,4).join(' '))}};
 const be=makeBackend();Object.assign(be.sheets,{Inventory:STK.map(p=>({...p,variants:'[]'})),Invoices:INV.map(x=>({...x,itemsArr:JSON.stringify(x.itemsArr)}))});
 const p=await openApp(be,{vc_stk:STK,vc_inv:INV},{});
 try{
  await p.evaluate(()=>{checkFollowupPopup=()=>{};checkReviewPopup=()=>{}});await waitIdle(p,60000);
  const before=await p.evaluate(()=>JSON.stringify(invoices.map(i=>[i.id,i.isShipped,i.status,i.grandTotal])));
  for(const [l,vp] of [['small phone',{width:320,height:640}],['phone',{width:390,height:844}],['laptop',{width:1366,height:760}]]){
   await p.setViewportSize(vp);
   await p.evaluate(()=>{document.querySelectorAll('.modal-bg.open').forEach(x=>x.classList.remove('open'));openInvEdit(7)});
   await p.waitForSelector('#iem-sold-to-list > div',{state:'visible'});
   const rows=await p.evaluate(()=>[...document.querySelectorAll('#iem-sold-to-list > div')].map(d=>({t:d.innerText,w:d.scrollWidth-d.clientWidth})));
   if(l==='phone')CASES.forEach(([n,,want],i)=>ck(n+': '+(want||'no shipping word'),()=>{
    const r=rows.find(x=>x.t.includes(INV[i].invNo));assert.ok(r,'row is listed');assert.doesNotMatch(r.t,/Pending/);
    const line=r.t.split('\n').find(x=>/19-12-2026/.test(x)),last=(/(Not shipped yet|Shipped)$/.exec(line.trim())||['',''])[1];assert.equal(last,want);
    assert.doesNotMatch(line,/·\s*$/,'no dot left hanging');}));
   ck(l+': every bill is listed and no row is cut off',()=>{assert.equal(rows.filter(r=>/INV\//.test(r.t)).length,CASES.length);assert.ok(rows.every(r=>r.w<=1))});
   if(process.env.SHOT){await p.locator('#iem-sold-to-section').scrollIntoViewIfNeeded();await p.screenshot({path:process.env.SHOT+l.replace(' ','')+'.png'});}
  }
  const after=await p.evaluate(()=>JSON.stringify(invoices.map(i=>[i.id,i.isShipped,i.status,i.grandTotal])));ck('Bills are the same as before',()=>assert.equal(after,before));
  ck('No errors on the page',()=>assert.deepEqual(p.errors,[]));
 }catch(e){bad++;console.log('FAIL stopped: '+e.message)}finally{await p.close2()}
 process.exit(bad?1:0)})();
