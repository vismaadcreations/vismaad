// v15.20.0: one-tap DS button beside Filters on Sales.
const {makeBackend,openApp,waitIdle}=require('./harness');const assert=require('assert');
const NOW=Date.now(),D=n=>new Date(NOW-n*864e5).toISOString().slice(0,10),T0=new Date(NOW-3600e3).toISOString();
// dropship: I1 (delivered), I3 (mixed bill, one DS suit), I4 (supplier not chosen yet), I5 (cancelled). Own stock: I0, I2 (delivered).
const L=(ds)=>({id:1,prodNo:'',desc:'Suit',hsn:'540754',qty:1,unitPrice:1000,discType:'rs',disc:0,...(ds?{dsSupId:ds}:{})});
const mk=(i,name,items,o={})=>({id:'I'+i,invNo:'INV/2026-27/0'+(87-i),invDate:D(i),grandTotal:1000,shipping:50,shippingCost:0,discount:0,invoiceStatus:'Active',custName:name,custPhone:'987654321'+i,custState:'Punjab',dispatchMethod:'indiapost',tracking:'',itemsArr:items,updatedAt:T0,invUpdatedAt:T0,...o});
const INV=[mk(0,'Harpreet Kaur',[L()]),mk(1,'Neha Sharma',[L('S1')],{dispatchMethod:'hand'}),mk(2,'Fatima Khan',[L()],{dispatchMethod:'hand'}),mk(3,'Pooja Verma',[L(),L('S1')]),mk(4,'Gurleen Kaur',[L('__pending__')]),mk(5,'Kavita Joshi',[L('S2')],{invoiceStatus:'Cancelled'})];
const PH={width:390,height:844},SM={width:320,height:600},LP={width:1366,height:720};
const tests=[],T=(n,vp,f,inv=INV)=>tests.push([n,async()=>{const be=makeBackend();be.sheets.Invoices=JSON.parse(JSON.stringify(inv));
  const p=await openApp(be,{vc_inv:inv});try{await p.setViewportSize(vp);await p.waitForTimeout(1300);await waitIdle(p,60000);
  await p.evaluate(()=>showPage('sales',document.getElementById('bnav-sales')));await p.waitForTimeout(150);await f(p,be);assert.deepEqual(p.errors,[])}finally{await p.close2()}}]);
const B='#sales-ds-btn',txt=p=>p.innerText(B),on=p=>p.getAttribute(B,'aria-pressed'),ids=p=>p.evaluate(()=>salesFiltered.map(x=>x.id).sort().join());
for(const [n,vp] of [['phone',PH],['small phone',SM],['laptop',LP]])T(n+': on the Filters line, easy to tap, tap on and off, nothing sticks out',vp,async p=>{
  assert.equal(await txt(p),'DS 4');assert.equal(await on(p),'false');
  const b=await p.locator(B).boundingBox(),f=await p.locator('#sales-filt-btn').boundingBox();
  assert.ok(Math.abs(b.y+b.height/2-f.y-f.height/2)<4&&b.x+b.width<=f.x,'one line');assert.ok(await p.locator(B).evaluate(e=>e.offsetHeight>=36&&e.offsetWidth>=44));
  const w0=f.x+f.width;await p.click(B);assert.equal(await on(p),'true');assert.equal(await ids(p),'I1,I3,I4,I5');assert.match(await p.textContent('#sel-count'),/\(4\)/);
  const g=await p.locator('#sales-filt-btn').boundingBox(),b2=await p.locator(B).boundingBox();assert.ok(Math.abs(g.x+g.width-w0)<2&&g.x+g.width<=vp.width);assert.ok(Math.abs(b2.y+b2.height/2-g.y-g.height/2)<4);
  assert.ok(await p.evaluate(()=>{const e=document.getElementById('scroll-area');return e.scrollWidth<=e.clientWidth+1}));
  await p.click(B);assert.equal(await on(p),'false');assert.equal(await ids(p),'I0,I1,I2,I3,I4,I5')});
T('works together with status, search and dates; the count follows them',PH,async p=>{
  await p.click('#sales-chips button:has-text("By hand")');assert.equal(await txt(p),'DS 1');assert.equal(await ids(p),'I1,I2');
  await p.click(B);assert.equal(await ids(p),'I1');assert.equal(await txt(p),'DS 1');
  await p.click('#sales-chips button:has-text("All")');assert.equal(await ids(p),'I1,I3,I4,I5');
  await p.fill('#sales-search','pooja');await p.waitForTimeout(500);assert.equal(await txt(p),'DS 1');assert.equal(await ids(p),'I3');
  await p.fill('#sales-search','fatima');await p.waitForTimeout(500);assert.equal(await txt(p),'DS 0');assert.equal(await ids(p),'');
  await p.fill('#sales-search','');await p.waitForTimeout(500);await p.evaluate(a=>salesSetRange(a[0],a[1]),[D(3),D(1)]);assert.equal(await txt(p),'DS 2');assert.equal(await ids(p),'I1,I3')});
T('Filters: Only dropshipped is gone, Hide stays as on/off, Reset clears both',PH,async p=>{
  await p.click(B);assert.match(await p.innerText('#sales-filt-btn'),/^Filters ▾$/,'DS shows on its own button');await p.click('#sales-filt-btn');
  assert.ok(!/Only dropshipped/.test(await p.innerText('#sales-ds-row')));assert.equal(await p.locator('#sales-ds-row button').count(),1);
  await p.click('#sdsbtn-hide');assert.equal(await on(p),'false');assert.equal(await txt(p),'DS 4','count stays while DS is hidden');assert.equal(await ids(p),'I0,I2');assert.match(await p.innerText('#sales-filt-btn'),/Filters · 1/);
  await p.click('#sdsbtn-hide');assert.equal(await ids(p),'I0,I1,I2,I3,I4,I5');await p.click('#sdsbtn-hide');
  await p.click(B);assert.equal(await ids(p),'I1,I3,I4,I5','from Hide, one tap shows only DS');assert.ok(!/\bon\b/.test(await p.getAttribute('#sdsbtn-hide','class')));
  await p.click('#sales-filt-reset');assert.equal(await on(p),'false');assert.equal(await ids(p),'I0,I1,I2,I3,I4,I5')});
T('opening a non-dropship bill from Home or a product works while DS is on',PH,async p=>{
  // v15.58.0: a bill opens over the page you are on, so the Sales list and its DS filter are left as they were
  await p.click(B);await p.evaluate(()=>{showPage('dash');openInvoiceFromDash('I0')});await p.waitForTimeout(300);assert.equal(await p.evaluate(()=>editingInvId+'|'+curPage),'I0|dash');await p.evaluate(()=>closeEditModal());
  await p.evaluate(()=>viewInvoiceFromInventory('I2'));await p.waitForTimeout(400);assert.equal(await p.evaluate(()=>currentInv.id),'I2');assert.ok(await p.locator('#bill-page').isVisible());await p.evaluate(()=>vcNavTab('sales',document.getElementById('bnav-sales')));assert.equal(await on(p),'true');assert.equal(await ids(p),'I1,I3,I4,I5')});
T('select all picks only the DS bills shown',PH,async p=>{await p.click(B);await p.click('#sales-filt-btn');await p.click('#sales-sel-btn');await p.check('#sel-all-cb');assert.equal(await p.evaluate(()=>getSelectedInvoices().map(i=>i.id).sort().join()),'I1,I3,I4,I5')});
T('no dropship bills: no DS button; it stays while its filter is on',PH,async p=>{assert.equal(await p.locator(B).isVisible(),false);await p.evaluate(()=>setSalesDsFilter('only'));assert.equal(await p.locator(B).isVisible(),true);assert.match(await p.innerText('#sales-list'),/No invoices found/);await p.click(B);assert.equal(await p.locator(B).isVisible(),false);assert.equal(await ids(p),'I0,I2')},[INV[0],INV[2]]);
T('odd data: bad suit lists and script text do not break the page or drop bills',PH,async p=>{
  const n=await p.evaluate(()=>{const base={invDate:'2026-12-01',grandTotal:1,invoiceStatus:'Active',custName:'x'};
    const bad=[null,undefined,'junk',5,{},[null],[undefined,5,'a'],[{dsSupId:'<img src=x onerror=window.__x=1>'}]];
    bad.forEach((a,i)=>_vcAllInvs().push({...base,id:'B'+i,invNo:'BAD-'+i,itemsArr:a}));renderSales();return salesFiltered.filter(x=>/^B/.test(x.id)).length});
  const base=await p.evaluate(()=>document.getElementById('sales-list').innerText.includes('damaged'));assert.ok(n>=1&&(n===8||base),'shown '+n);assert.equal(await txt(p),'DS 5');
  await p.click(B);await p.waitForTimeout(200);assert.equal(await p.evaluate(()=>window.__x),undefined);assert.equal(await on(p),'true')});
T('an unreadable date is not reported for a bill the DS filter already leaves out',PH,async p=>{
  await p.evaluate(()=>{salesSetRange('2026-01-01','2027-12-31');setSalesDsFilter('hide')});assert.ok(!/date could not be read/.test(await p.innerText('#sales-list')));
  await p.evaluate(()=>setSalesDsFilter('only'));assert.match(await p.innerText('#sales-list'),/1 bill left out/)},[...INV,mk(9,'Bad Date',[L('S1')],{invDate:'soon'})]);
(async()=>{let bad=0;for(const [n,f] of tests){try{await f();console.log('PASS',n)}catch(e){bad++;console.log('FAIL',n,'\n   ',e.message.split('\n').slice(0,6).join(' | '))}}console.log((tests.length-bad)+'/'+tests.length+' passed');process.exit(bad?1:0)})();
