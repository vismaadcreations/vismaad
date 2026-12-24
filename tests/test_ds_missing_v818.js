// v15.18.0 Dropship Report: missing cost price / shipping stand out, one tap opens the bill at the right box, "Missing details" list.
const {makeBackend,openApp,waitIdle}=require('./harness');const assert=require('assert');
const NOW=Date.now(),D=n=>new Date(NOW-n*864e5).toISOString().slice(0,10),T0=new Date(NOW-36e5).toISOString();
const it=o=>Object.assign({prodNo:'',desc:'Suit',hsn:'540754',qty:1,unitPrice:1000,costPrice:600,discType:'rs',discVal:'',disc:0},o||{});
const ds=o=>it(Object.assign({dsSupId:'S1',dsSupName:'Amrit Textiles',dsDate:D(2),dsPaid:false,dsPaidDate:'',dsUpfront:false,dsShipPaid:false},o||{}));
const inv=(id,items,o)=>Object.assign({id,invNo:'INV-'+id,invDate:D(2),grandTotal:1050,suitsTotal:1000,shipping:50,shippingCost:0,discount:0,invoiceStatus:'Active',custName:'Cust '+id,custState:'Punjab',
  dispatchMethod:'indiapost',tracking:'CP10000000'+(id.charCodeAt(0)%10)+'IN',itemsArr:items,updatedAt:T0,invUpdatedAt:T0},o||{});
const INVS=()=>[
  inv('A',[ds()],{shippingCost:107}),                                            // complete
  inv('B',[ds({costPrice:0})],{shippingCost:60}),                                // cost missing
  inv('C',[ds()]),                                                               // tariff missing, posted
  inv('E',[ds({costPrice:''})],{tracking:''}),                                   // both missing, not posted
  inv('F',[ds()],{tracking:'',dispatchMethod:'hand'}),                           // hand delivered: complete
  inv('G',[ds({costPrice:0})],{tracking:'',dispatchMethod:'walkin'}),            // hand over, cost missing only
  inv('H',[ds({dsShipPaid:true,dsShipPaidDate:D(1)})]),                          // marked paid, no amount
  inv('I',[ds()],{tracking:'',invoiceStatus:'Cancelled'}),                       // cancelled before posting: no shipping to ask
  inv('J',[ds(),ds({costPrice:0,desc:'Second'})],{shippingCost:80}),             // second line only
  inv('K',[it({costPrice:0})]),                                                  // own suit: never listed
  inv('L',[ds({costPrice:0,dsSupId:'S2',dsSupName:'Bala & Co'})],{shippingCost:9}),
];
const tests=[];const T=(n,f)=>tests.push({n,f});
async function start(l,vp){
  l=l||INVS();const sup=[{id:'S1',name:'Amrit Textiles',updatedAt:T0},{id:'S2',name:'Bala & Co',updatedAt:T0}];
  const be=makeBackend();be.sheets.Invoices=JSON.parse(JSON.stringify(l));be.sheets.Suppliers=sup;
  const page=await openApp(be,{vc_inv:l,vc_sup:sup});if(vp)await page.setViewportSize(vp);
  await page.waitForTimeout(1500);await waitIdle(page,60000);await page.evaluate(()=>showSubPage('dsreport'));return{be,page};
}
const run=(n,f,l,vp)=>T(n,async()=>{const x=await start(l&&l(),vp);try{await f(x.page,x.be);assert.deepEqual(x.page.errors,[]);}finally{await x.page.close2();}});
const missRows=p=>p.$$eval('tr[data-ds-miss]',e=>e.map(x=>x.dataset.dsMiss));
const invOf=(p,id)=>p.evaluate(id=>{const i=invoices.find(x=>x.id===id);return{ship:i.shippingCost,cost:expandItems(i.itemsArr).map(x=>x.costPrice)};},id);

run('Unit: what counts as missing',async p=>{
  const r=await p.evaluate(()=>Object.fromEntries(_dsRows().map(r=>[r.inv.id+r.idx,(r.missCost?'c':'')+(r.missShip?'s':'')])));
  assert.deepEqual(r,{A0:'',B0:'c',C0:'s',E0:'cs',F0:'',G0:'c',H0:'s',I0:'',J0:'',J1:'c',L0:'c'});
});
run('Unit: junk, negative and zero amounts',async p=>{
  const r=await p.evaluate(()=>Object.fromEntries(_dsRows().map(r=>[r.inv.id,(r.missCost?'c':'')+(r.missShip?'s':'')])));
  assert.deepEqual(r,{A:'cs',B:'s',C:'s'});
},()=>[inv('A',[ds({costPrice:'junk'})],{shippingCost:'junk'}),inv('B',[ds()],{shippingCost:-4}),inv('C',[ds({costPrice:'600'})],{shippingCost:'0'})]);
run('Articles: amber rows with Add cost / Add shipping in the empty box; complete rows plain',async p=>{
  assert.deepEqual((await missRows(p)).sort(),['B_0','C_0','E_0','G_0','H_0','J_1','L_0']);
  const fills=await p.$$eval('tr[data-ds-miss] [data-ds-fill]',e=>e.map(x=>x.dataset.dsFill+' '+x.innerText.trim()));
  assert.deepEqual(fills.sort(),['cost|B_0 Add cost','cost|E_0 Add cost','cost|G_0 Add cost','cost|J_1 Add cost','cost|L_0 Add cost','ship|C_0 Add shipping','ship|E_0 Add shipping','ship|H_0 Add shipping']);
  const bg=await p.$eval('tr[data-ds-miss="B_0"]',e=>getComputedStyle(e).backgroundColor);assert.equal(bg,'rgb(254, 243, 199)');
});
run('Shipping marked paid with no amount is flagged on the row, the card, the dues list and the Excel',async p=>{
  assert.match(await p.locator('tr[data-ds-miss="H_0"]').innerText(),/Paid, no amount/);
  for(const t of['#dsd-tab-art','#dsd-tab-dues']){await p.click(t);assert.match(await p.locator('[data-ds-sup="S1"]').innerText(),/1 bill marked shipping paid with no amount/);}
  await p.click('#dsd-show-all');assert.match(await p.locator('[data-dsd-row="H|S1"]').innerText(),/Paid, no amount/i);
  const csv=await p.evaluate(async()=>{let b;window.vcSaveFile=x=>{b=x;};_dsSetTab('art');exportDSExcel();return b.text();});
  assert.match(csv.split('\n').find(l=>l.startsWith('INV-H,')),/"Paid, no amount"/);
});
run('Missing-cost warning shows on both tabs, and dues rows carry the buttons',async p=>{
  for(const t of['#dsd-tab-art','#dsd-tab-dues']){await p.click(t);assert.match(await p.locator('[data-ds-sup="S1"]').innerText(),/4 article\(s\) missing cost price/);}
  assert.equal(await p.locator('[data-dsd-row="B|S1"] [data-ds-fill="cost|B_0"]').count(),1);
  assert.equal(await p.locator('[data-dsd-row="C|S1"] [data-ds-fill="ship|C_0"]').count(),1);
  assert.equal(await p.locator('[data-dsd-row="J|S1"] [data-ds-fill="cost|J_1"]').count(),1);
  assert.equal(await p.locator('[data-dsd-row="A|S1"] [data-ds-fill]').count(),0);
});
run('Missing details button: count, only those suits, supplier filter, off again, from the dues tab',async p=>{
  const b=p.locator('#ds-miss');assert.match(await b.innerText(),/Missing details \(7\)/);
  const all=await p.evaluate(()=>JSON.stringify(_dsTotals(_dsRows())));
  await b.click();assert.equal(await p.locator('.ds-scroll tbody tr').count(),7);assert.equal(await b.getAttribute('aria-pressed'),'true');
  assert.match(await p.locator('[data-ds-sup="S1"]').innerText(),/Articles: 9/,'supplier totals stay whole (the cancelled one is apart since v15.21.0)');
  assert.equal(await p.evaluate(()=>JSON.stringify(_dsTotals(_dsRows()))),all);
  await p.selectOption('#ds-sup','S2');assert.match(await b.innerText(),/\(1\)/);assert.equal(await p.locator('.ds-scroll tbody tr').count(),1);
  await p.selectOption('#ds-sup','all');await b.click();assert.equal(await p.locator('.ds-scroll tbody tr').count(),10);
  await p.click('#dsd-tab-dues');await p.click('#ds-miss');
  assert.equal(await p.getAttribute('#dsd-tab-art','aria-pressed'),'true');assert.equal(await p.locator('.ds-scroll tbody tr').count(),7);
  await p.click('#dsd-tab-dues');assert.equal(await p.getAttribute('#ds-miss','aria-pressed'),'false');
});
run('No missing details: no button',async p=>{assert.equal(await p.locator('#ds-miss').count(),0);},()=>[INVS()[0]]);
run('Tap Add cost: that bill opens at that suit; saving clears it here and reaches the sheet',async(p,be)=>{
  await p.click('#ds-miss');await p.click('[data-ds-fill="cost|J_1"]');
  assert.match(await p.locator('#edit-modal-subtitle').innerText(),/INV-J/);
  assert.deepEqual(await p.evaluate(()=>[document.activeElement.dataset.ix,document.getElementById('edit-modal').contains(document.elementFromPoint(innerWidth/2,innerHeight/2))]),['1',true]);
  await p.keyboard.type('450');await p.locator('#edit-modal .btn-p',{hasText:'Save Changes'}).click();await p.waitForTimeout(900);
  assert.deepEqual((await invOf(p,'J')).cost,[600,450]);assert.equal((await missRows(p)).includes('J_1'),false);
  assert.match(await p.locator('#ds-miss').innerText(),/\(6\)/);assert.equal(await p.locator('#ds-report-content').isVisible(),true);
  const row=be.sheets.Invoices.find(x=>x.id==='J');const a=typeof row.itemsArr==='string'?JSON.parse(row.itemsArr):row.itemsArr;assert.equal(+(a[1].costPrice||a[1].c),450);
});
run('Tap Add shipping: opens at the shipping box; paid mark is kept and the flag goes; last one shows a clear message',async p=>{
  await p.click('#ds-miss');await p.click('[data-ds-fill="ship|H_0"]');
  assert.equal(await p.evaluate(()=>document.activeElement.id),'edit-ship-cost');
  await p.keyboard.type('88.5');await p.locator('#edit-modal .btn-p',{hasText:'Save Changes'}).click();await p.waitForTimeout(900);
  assert.equal((await invOf(p,'H')).ship,88.5);assert.match(await p.locator('#ds-report-content').innerText(),/Nothing missing/);
  assert.match(await p.locator('[data-ds-sup="S1"]').innerText(),/Paid ₹88\.50/);assert.doesNotMatch(await p.locator('[data-ds-sup="S1"]').innerText(),/no amount/);
  await p.click('#ds-miss');assert.equal(await p.locator('.ds-scroll tbody tr').count(),1);
},()=>[INVS()[6]]);
run('Tapping anywhere on an amber row opens the bill; its other buttons and plain rows do not',async p=>{
  const open=()=>p.evaluate(()=>document.getElementById('edit-modal').classList.contains('open')),foc=()=>p.evaluate(()=>document.activeElement.id||'');
  const c=k=>p.locator('tr[data-ds-miss="'+k+'"] td').first();
  assert.match(await c('E_0').innerText(),/Add cost, shipping/);assert.match(await c('C_0').innerText(),/Add shipping/);
  await c('E_0').click();assert.match(await foc(),/^edit-lc-/);await p.evaluate(()=>closeEditModal());
  await c('C_0').click();assert.equal(await foc(),'edit-ship-cost');await p.evaluate(()=>closeEditModal());
  await p.click('[data-ds-suit="C_0"]');assert.equal(await open(),false);
  await p.locator('.ds-scroll tbody tr').first().locator('td').first().click();assert.equal(await open(),false);
  await p.evaluate(()=>{const x=invoices.find(i=>i.id==='C'),a=expandItems(x.itemsArr);a[0].dsPaid=a[0].dsUpfront=false;x.itemsArr=a;toggleDSSelectMode();});await p.locator('tr[data-ds-miss="C_0"] input').check();assert.equal(await open(),false);
});
run('Cancel changes nothing; a deleted bill gives a message; Sales Edit still works',async p=>{
  await p.click('[data-ds-fill="cost|B_0"]');await p.keyboard.type('9');await p.locator('#edit-modal .btn-o',{hasText:'Cancel'}).click();
  assert.deepEqual((await invOf(p,'B')).cost,[0]);assert.ok((await missRows(p)).includes('B_0'));
  await p.evaluate(()=>_dsFill('nope','cost',0));assert.equal(await p.evaluate(()=>document.getElementById('edit-modal').classList.contains('open')),false);
  await p.evaluate(()=>{showPage('sales',document.getElementById('bnav-sales'));editInvoiceByIdx(salesFiltered.findIndex(x=>x.id==='A'));});
  assert.match(await p.locator('#edit-modal-subtitle').innerText(),/INV-A/);
});
run('Sideways position of the table is kept after a change',async p=>{
  const r=await p.evaluate(()=>{document.querySelector('.ds-scroll').scrollLeft=300;renderDSReport();return document.querySelector('.ds-scroll').scrollLeft;});assert.equal(r,300);
});
run('Excel follows the Missing details list',async p=>{
  await p.click('#ds-miss');const r=await p.evaluate(async()=>{let b,n;window.vcSaveFile=(x,y)=>{b=x;n=y;};exportDSExcel();return[(await b.text()).split('\n').length,n];});
  assert.equal(r[0],8);assert.match(r[1],/^DS-Missing-details-/);
});
for(const [n,vp] of [['phone',{width:390,height:844}],['small phone',{width:320,height:640}],['computer',{width:1366,height:768}]])run('Layout on '+n,async p=>{
  for(const t of['#dsd-tab-art','#dsd-tab-dues']){
    await p.click(t);const o=await p.evaluate(()=>[document.documentElement.scrollWidth-innerWidth,[...document.querySelectorAll('#ds-report-content button,#ds-report-content [data-dsd-row]')].filter(x=>!x.closest('.ds-scroll')&&x.getBoundingClientRect().right>innerWidth+1).length,Math.min(...[...document.querySelectorAll('[data-ds-fill]')].map(x=>x.getBoundingClientRect().height))]);
    assert.ok(o[0]<=0);assert.equal(o[1],0);assert.ok(o[2]>=32,'tap size '+o[2]);
    if(process.env.SHOTS){await p.locator(t==='#dsd-tab-art'?'.ds-scroll':'#dsd-xlsx').scrollIntoViewIfNeeded();await p.waitForTimeout(500);await p.screenshot({path:process.env.SHOTS+'/'+n.replace(' ','_')+t.slice(1)+'.png'});}
  }
},null,vp);
run('Security: hostile bill ids, names and numbers run nothing in the new buttons',async p=>{
  await p.evaluate(()=>{window.__x=undefined;});
  for(const t of['#dsd-tab-art','#dsd-tab-dues']){await p.click(t);if(t.includes('dues'))await p.click('#dsd-show-all');
    const n=await p.locator('[data-ds-fill]').count();assert.ok(n>=2);
    for(let i=0;i<n;i++){await p.locator('[data-ds-fill]').nth(i).click();assert.equal(await p.evaluate(()=>document.getElementById('edit-modal').classList.contains('open')),true);await p.evaluate(()=>closeEditModal());}}
  assert.equal(await p.evaluate(()=>window.__x),undefined);assert.equal(await p.locator('#ds-report-content img').count(),0);
},()=>{const X='"><img src=x onerror="window.__x=1">',Q="');window.__x=2;//\\";return[inv(Q,[ds({costPrice:0,desc:X,dsSupName:X})],{invNo:X,custName:X,tracking:'CP100000001IN'}),inv("a_b'c",[ds({costPrice:0})],{invNo:Q})];});
(async()=>{let p=0,f=0;const only=process.env.ONLY;for(const t of tests){if(only&&!t.n.includes(only))continue;try{await t.f();p++;console.log('PASS '+t.n);}catch(e){f++;console.log('FAIL '+t.n+'\n   '+String(e.message).slice(0,700));}}console.log(p+' passed, '+f+' failed');process.exit(f?1:0);})();
