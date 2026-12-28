// v15.30.0: eight gaps found when the day's updates were checked together. Made-up data only.
const {makeBackend,openApp,waitIdle}=require('./harness');const assert=require('assert');
const T0='2026-12-20T06:00:00.000Z',LONG='Sat Dec 12 2026 00:00:00 GMT+0530 (India Standard Time)';
const it=o=>Object.assign({prodNo:12,desc:'Pink Suit',hsn:'540754',qty:1,unitPrice:1000,costPrice:600,discType:'rs',discVal:'',disc:0},o||{});
const ds=o=>it(Object.assign({dsSupId:'S1',dsSupName:'Amrit Textiles',dsDate:'2026-12-10'},o||{}));
const inv=(id,items,o)=>{const t=items.reduce((s,i)=>s+i.qty*i.unitPrice,0);const r=Object.assign({id,invNo:'INV-'+id,invDate:'2026-12-10',suitsTotal:t,shipping:0,shippingCost:0,discount:0,invoiceStatus:'Active',isGST:false,custName:'Cust '+id,custPhone:'9000000001',custState:'Delhi',dispatchMethod:'indiapost',dispatchDate:'',tracking:'',itemsArr:items,costPrice:items.reduce((s,i)=>s+i.qty*i.costPrice,0),updatedAt:T0,invUpdatedAt:T0},o||{});
  if(r.grandTotal===undefined)r.grandTotal=t+r.shipping-r.discount;return r;};
const prod=o=>Object.assign({prodNo:12,name:'Pink Suit',fabric:'Silk',qty:5,qtySold:4,qtyOriginal:9,sellPrice:1000,cost:600,variants:[],linkedInvoices:[],dateAdded:'2026-12-01',updatedAt:T0},o||{});
const J=x=>JSON.parse(JSON.stringify(x)),row=r=>Object.fromEntries(Object.entries(r).map(([k,v])=>[k,v&&typeof v==='object'?JSON.stringify(v):String(v)]));
const tests=[];
const run=(n,l,f,x={})=>tests.push({n,f:async()=>{
  const sup=x.sup||[{id:'S1',name:'Amrit Textiles',openingOwed:5000,updatedAt:T0},{id:'S2',name:'Bela',updatedAt:T0}],ps=x.ps||[prod()];
  const be=makeBackend();be.sheets.Invoices=J(l);be.sheets.Suppliers=sup;be.sheets.Inventory=J(ps);if(x.sheet)x.sheet(be);
  const p=await openApp(be,{vc_inv:l,vc_sup:sup,vc_stk:ps,...(x.seed||{})});if(x.vp)await p.setViewportSize(x.vp);
  await p.waitForTimeout(1200);await waitIdle(p,60000);
  try{await f(p,be);assert.deepEqual(p.errors,[]);}finally{await p.close2();}
}});
const pl=(p,per='all')=>p.evaluate(x=>{const d=_plPeriodData(x,'all');return renderPLContent(d.inv,d.pur,{...d.opts,calcOnly:true}).netProfit;},per);
const wtb=p=>p.evaluate(()=>vcWtbData(invoices,inventory,{months:'all',eraStart:''}).groups.fabric[0]);

// 1
run('1 What to buy: own suit on a part-dropship bill shows its own profit',[inv('A',[it(),ds({qty:2,prodNo:''})],{shipping:100})],async p=>{const g=await wtb(p);assert.equal(g.sold,1);assert.equal(g.profitPer,400);});
run('1 What to buy: bill discount shared over all suits; a line split 1 of 2 counts right',[inv('A',[it({splitKey:'k'}),ds({splitKey:'k'})],{discount:200})],async p=>{assert.equal((await wtb(p)).profitPer,300);});
run('1 What to buy: bills with no dropship are as before',[inv('A',[it({qty:2,discVal:100,disc:100})],{discount:300})],async p=>{assert.equal((await wtb(p)).profitPer,250);});
// 2
run('2 New bill from another device counts at once, no restart',[inv('A',[it()])],async p=>{
  const r=await p.evaluate(()=>{const i=invoices.find(x=>x.id==='N');renderDashProfit();return[i.invDate,_plPeriodData('all','all').inv.some(x=>x.id==='N'),document.getElementById('ds-profit').textContent];});
  assert.deepEqual(r,['2026-12-12',true,'₹800']);},{sheet:be=>{be.sheets.Invoices.push(row(inv('N',[it()],{invDate:LONG})));}});
run('2 A bill date that cannot be read is kept as it came, nothing breaks',[inv('A',[it()])],async p=>{
  assert.deepEqual(await p.evaluate(()=>['zzz','',undefined].map(d=>parseInvoiceRow({id:'q',invDate:d}).invDate)),['zzz','',undefined]);});
// 3
const partner=(p,ids)=>p.evaluate(async ids=>{S.partnerWa='910000000000';getSelectedInvoices=()=>invoices.filter(i=>ids.includes(i.id));pinToCity=async()=>'';await showPartnerReport();return document.getElementById('pr-preview').value;},ids);
run('3 Partner Report: sale and profit after discount, and it says so',[inv('A',[it({unitPrice:2550,costPrice:2090}),it({prodNo:13,unitPrice:2395,costPrice:1850})],{discount:195}),inv('B',[it()],{shipping:100,shippingCost:60})],async p=>{
  const t=await partner(p,['A','B']);assert.match(t,/Discount given: ₹195/);assert.match(t,/\*PROFIT: ₹1,250\*/);assert.match(t,/Sale: ₹5,750/);
  const one=await partner(p,['B']);assert.doesNotMatch(one,/Discount/);assert.match(one,/\*PROFIT: ₹440\*/);});
run('3 Partner Report: a suit\'s own discount stays with that suit',[inv('A',[it({discVal:100,disc:100}),it({prodNo:13,unitPrice:500,costPrice:300})],{discount:100})],async p=>{
  const t=await partner(p,['A']);assert.match(t,/#12: cost ₹600 → sold ₹900/);assert.match(t,/#13: cost ₹300 → sold ₹500/);});
// 4
const CN=o=>Object.assign({id:'c1',cnNo:'CN-1',cnDate:LONG,creditAmount:'145',gstReversed:'0',refInvId:'A',isGST:'false',updatedAt:T0},o||{});
run('4 P&L takes off a credit note whose date came as long text',[inv('A',[it()])],async p=>{
  assert.equal(await pl(p),255);assert.equal(await p.evaluate(()=>creditNotes[0].cnDate),'2026-12-12');
  await p.reload();await p.waitForTimeout(1500);assert.equal(await pl(p),255);},{sheet:be=>{be.sheets.CreditNotes=[CN()];}});
run('4 A credit note outside the period, or with an unreadable date, is not taken off',[inv('A',[it()])],async p=>{
  assert.equal(await p.evaluate(()=>{const d=_plPeriodData('all','all');return renderPLContent(d.inv,d.pur,{...d.opts,from:'2026-12-01',to:'2026-12-11',calcOnly:true}).netProfit;}),400);
  assert.equal(await p.evaluate(()=>{creditNotes[0].cnDate='junk';const d=_plPeriodData('all','all');return renderPLContent(d.inv,d.pur,{...d.opts,calcOnly:true}).netProfit;}),400);},{sheet:be=>{be.sheets.CreditNotes=[CN()];}});
// 5
const V=(id,o)=>inv(id,[it()],Object.assign({shipping:50,invoiceStatus:'Cancelled',dispatchDate:'2026-12-11'},o));
const spend=p=>p.evaluate(()=>{showSubPage('courierspend');_csFrom='2026-12-01';_csTo='2026-12-31';document.getElementById('cs-from').value=_csFrom;document.getElementById('cs-to').value=_csTo;renderCourierSpend();return document.getElementById('cs-content').innerText;});
const csv=p=>p.evaluate(async()=>{let b;vcSaveFile=x=>{b=x;};exportCourierSpend();return b.text();});
run('5 Cancelled before posting: shipping is not income, not in Courier Spend',[V('A')],async p=>{assert.equal(await pl(p),0);assert.match(await spend(p),/No dispatched orders/);});
for(const [n,o,v] of [['tracking number',{tracking:'CP000000001IN'},50],['courier cost',{shippingCost:80},-30],['shipped mark',{isShipped:true},50],['delivered mark',{deliveredManual:true},50],['Returned status',{invoiceStatus:'Returned'},50]])
  run('5 Cancelled or returned after posting still counts: '+n,[V('A',o)],async p=>{assert.equal(await pl(p),v);assert.match(await spend(p),/TOTAL/);assert.match(await csv(p),/TOTAL,1,/);});
// 6
run('6 Average postage leaves out the one-time Rs 50 entries only',[inv('A',[it()],{shippingCost:120}),inv('B',[ds({qty:2})],{shippingCost:100}),inv('C',[ds(),it()],{shippingCost:100}),inv('D',[ds()],{shippingCost:80}),inv('E',[ds()],{shippingCost:50,invDate:'2026-12-24'}),inv('F',[it()],{shippingCost:50})],async p=>{
  assert.equal(await p.evaluate(()=>cpnAvgPostage(invoices)),(120+80+50+50)/4);
  assert.equal(await p.evaluate(()=>cpnAvgPostage([null,{},{shippingCost:70,itemsArr:'junk'},{shippingCost:90,itemsArr:null}])),80);});
// 7
run('7 Sold to: dropship-only bills are not listed; part-dropship shows our pieces only',[inv('A',[it({qty:2,splitKey:'k'}),ds({splitKey:'k'})]),inv('B',[ds()]),inv('C',[ds(),it({prodNo:13,spill:[{prodNo:12,qty:1}]})])],async p=>{
  assert.deepEqual(await p.evaluate(()=>inventory[0].linkedInvoices.slice().sort()),['A','C']);
  const t=await p.evaluate(()=>{renderSoldToSection(inventory[0]);return document.getElementById('iem-sold-to-list').textContent;});
  assert.match(t,/INV-A ×2/);assert.doesNotMatch(t,/INV-B/);assert.deepEqual(await p.evaluate(()=>[inventory[0].qty,inventory[0].qtySold]),[5,4]);
},{ps:[prod({linkedInvoices:['A','B','C','gone']}),prod({prodNo:13,name:'Gold'})].map(x=>x.prodNo===12?{...x,linkedInvoices:['A','B','C']}:x)});
// 8
const supPage=p=>p.evaluate(()=>{const d=document.createElement('div');d.innerHTML=_buildSuppliersPageHTML();return{all:d.textContent,s1:(d.querySelector('[data-sup-ds="S1"]')||{}).textContent||'',s2:!!d.querySelector('[data-sup-ds="S2"]'),top:(d.querySelector('#sup-ds-total')||{}).textContent||''};});
run('8 Suppliers page: dropship dues on their own line, You owe unchanged',[inv('A',[ds({qty:2})],{shippingCost:100})],async p=>{
  const r=await supPage(p);assert.match(r.s1,/1,300/);assert.equal(r.s2,false);assert.match(r.top,/1,300/);assert.match(r.top,/not included/i);assert.equal(await p.evaluate(()=>supNetOutstanding('S1')),5000);assert.match(r.all,/5,000/);
  assert.equal(await p.evaluate(()=>_dsTotals(_dsRows(false)).S1.suitDue+_dsTotals(_dsRows(false)).S1.shipDue),1300);});
run('8 No dropship dues: no line',[inv('A',[ds({dsPaid:true,dsShipPaid:true})],{shippingCost:50})],async p=>{const r=await supPage(p);assert.equal(r.s1,'');assert.equal(r.top,'');});
for(const [n,vp] of [['phone',{width:390,height:844}],['small phone',{width:320,height:568}],['computer',{width:1366,height:768}]])
  run('8 Line fits and opens the Dropship Report on '+n,[inv('A',[ds({qty:2})],{shippingCost:100})],async p=>{
    await p.evaluate(()=>showSubPage('suppliers'));const b=p.locator('[data-sup-ds="S1"]');await b.scrollIntoViewIfNeeded();
    const r=await b.boundingBox();assert.ok(r.x>=0&&r.x+r.width<=vp.width);
    if(process.env.SHOT)await p.screenshot({path:process.env.SHOT+'/sup_'+n.replace(' ','_')+'.png'});
    await b.locator('button').click();await p.waitForTimeout(200);assert.ok(await p.locator('#ds-report-content').isVisible());},{vp});
// security
run('Unsafe text in names and dates is shown as text',[inv('A',[ds({desc:'<img src=x onerror="window.__x=1">'})],{discount:10,shippingCost:50,custName:'<img src=x onerror="window.__x=1">'})],async p=>{
  await supPage(p);await p.evaluate(()=>showSubPage('suppliers'));await partner(p,['A']);await p.waitForTimeout(300);assert.equal(await p.evaluate(()=>window.__x),undefined);
},{sup:[{id:'S1',name:'<img src=x onerror="window.__x=1">',updatedAt:T0}]});
run('A supplier id with quotes cannot break out of the dropship line',[inv('A',[ds({dsSupId:'S"x'})],{shippingCost:50})],async p=>{
  const h=await p.evaluate(()=>_buildSuppliersPageHTML());assert(h.includes('data-sup-ds="S&quot;x"'),(h.match(/data-sup-ds.{20}/)||['no line'])[0]);
},{sup:[{id:'S"x',name:'Odd id',updatedAt:T0}]});
(async()=>{let bad=0;const [k,n]=(process.env.PART||'0/1').split('/').map(Number);for(const [i,t] of tests.entries()){if(i%n!==k%n||(process.env.ONLY&&!t.n.includes(process.env.ONLY)))continue;try{await t.f();console.log('PASS',t.n);}catch(e){bad++;console.log('FAIL',t.n,'\n   ',String(e.message).slice(0,400));}}console.log(bad?bad+' failed':'ALL PASS');process.exit(bad?1:0);})();
