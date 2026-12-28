// v15.21.0 Dropship Report: cancelled and returned suits in their own list, not counted as sale or profit; supplier took it back; refund due.
const {makeBackend,openApp,waitIdle}=require('./harness');const assert=require('assert');
const NOW=Date.now(),D=n=>new Date(NOW-n*864e5).toISOString().slice(0,10),T0=new Date(NOW-36e5).toISOString();
const ds=o=>Object.assign({prodNo:'',desc:'Suit',hsn:'540754',qty:1,unitPrice:1000,costPrice:600,discType:'rs',discVal:'',disc:0,dsSupId:'S1',dsSupName:'Amrit Textiles',dsDate:D(2),dsPaid:false,dsPaidDate:'',dsUpfront:false,dsShipPaid:false},o||{});
const inv=(id,items,o)=>Object.assign({id,invNo:'INV-'+id,invDate:D(2),grandTotal:1050,suitsTotal:1000,shipping:50,shippingCost:0,discount:0,invoiceStatus:'Active',custName:'Cust '+id,custState:'Punjab',
  dispatchMethod:'indiapost',tracking:'CP10000000'+(id.charCodeAt(0)%10)+'IN',itemsArr:items,updatedAt:T0,invUpdatedAt:T0},o||{});
const NP={tracking:''},CAN={invoiceStatus:'Cancelled'},RET={invoiceStatus:'Returned'},PAID={dsPaid:true,dsPaidDate:D(1)};
const INVS=()=>[
  inv('A',[ds()],{shippingCost:80}),                                          // normal
  inv('B',[ds()],{...NP,...CAN,dispatchDate:D(1)}),                           // cancelled before posting (planned dispatch date is not proof of posting)
  inv('C',[ds({qty:2})],{...CAN,shippingCost:90}),                            // cancelled after posting
  inv('E',[ds()],{...RET,shippingCost:70}),                                   // returned
  inv('F',[ds(PAID)],{...NP,...CAN}),                                         // paid, cancelled before posting
  inv('G',[ds({...PAID,dsShipPaid:true})],{...RET,shippingCost:60}),          // paid, returned
  inv('H',[ds({costPrice:0})],{...NP,...CAN}),                                // nothing due: no cost asked
  inv('I',[ds({costPrice:0})],{...RET}),                                      // returned, both missing
];
const tests=[];const T=(n,f)=>tests.push({n,f});
async function start(l,vp){
  l=l||INVS();const sup=[{id:'S1',name:'Amrit Textiles',updatedAt:T0}];
  const be=makeBackend();be.sheets.Invoices=JSON.parse(JSON.stringify(l));be.sheets.Suppliers=sup;
  const page=await openApp(be,{vc_inv:l,vc_sup:sup});if(vp)await page.setViewportSize(vp);
  await page.waitForTimeout(1500);await waitIdle(page,60000);await page.evaluate(()=>{showSubPage('dsreport');_dsOpen=new Set(['paid','dues','all','void','filt']);renderDSReport();});return{be,page};
}
const run=(n,f,l,vp)=>T(n,async()=>{const x=await start(l&&l(),vp);try{await f(x.page,x.be);assert.deepEqual(x.page.errors,[]);}finally{await x.page.close2();}});
const tot=p=>p.evaluate(()=>_dsTotals(_dsRows()).S1);
const item=(p,id)=>p.evaluate(id=>expandItems(invoices.find(x=>x.id===id).itemsArr)[0],id);
const row=(p,k)=>p.locator('[data-ds-void="'+k+'"]');
const card=p=>p.locator('[data-ds-sup="S1"]').innerText();

run('Totals: sale and pieces leave them out; suit and shipping due only when it was sent',async p=>{
  const t=await tot(p);
  assert.equal(t.articles,1);assert.equal(t.saleTotal,1000);assert.equal(t.shipCollected,50);assert.equal(t.shortfall,30);
  assert.equal(t.suitDue,600+1200+600,'A, C (2 pieces), E');assert.equal(t.suitPaid,600,'G is still paid for until taken back');
  assert.equal(t.shipDue,80+90+70);assert.equal(t.shipPaid,60);assert.equal(t.refundDue,600,'F was paid but never sent');assert.equal(t.voidCount,8);
  assert.match(await card(p),/Total Sale: ₹1,000\.00/);assert.match(await card(p),/Refund due from supplier: ₹600\.00/);assert.match(await card(p),/8 cancelled or returned/);
});
run('Own list below the normal list, with a count, and no profit or sale counted',async p=>{
  assert.equal(await p.locator('.ds-scroll tbody tr').count(),1);assert.equal(await p.locator('[data-ds-void]').count(),7);
  assert.match(await p.locator('#ds-f-void>summary').innerText(),/Cancelled or returned\s*7/);
  assert.ok(await p.evaluate(()=>document.querySelector('.ds-scroll').getBoundingClientRect().bottom<document.getElementById('ds-void-card').getBoundingClientRect().top));
  assert.match(await row(p,'B_0').innerText(),/Cancelled before posting[\s\S]*Nothing due/);assert.match(await row(p,'C_0').innerText(),/₹1,200\.00[\s\S]*Unpaid[\s\S]*₹90\.00/);
  assert.match(await row(p,'F_0').innerText(),/Refund due from supplier/);assert.match(await row(p,'E_0').innerText(),/Returned/);
  assert.equal(await row(p,'B_0').locator('[data-ds-back]').count(),0);assert.equal(await row(p,'E_0').locator('[data-ds-back]').count(),1);
});
run('Missing details: not asked when nothing is due; asked when still due',async p=>{
  const m=await p.evaluate(()=>Object.fromEntries(_dsRows().map(r=>[r.inv.id,(r.missCost?'c':'')+(r.missShip?'s':'')])));
  assert.deepEqual(m,{A:'',B:'',C:'',E:'',F:'',G:'',H:'',I:'cs'});
  assert.match(await p.locator('#ds-miss').innerText(),/\(1\)/);await p.click('#ds-miss');
  assert.equal(await p.locator('[data-ds-void]').count(),1);assert.equal(await p.locator('.ds-scroll').count(),0);
  assert.doesNotMatch(await p.locator('#ds-report-content').innerText(),/Nothing missing/);
  await row(p,'I_0').locator('[data-ds-fill^="cost"]').click();assert.match(await p.locator('#edit-modal-subtitle').innerText(),/INV-I/);
});
run('Supplier took it back: suit no longer due, shipping stays, reaches the sheet, undo works',async(p,be)=>{
  await row(p,'E_0').locator('[data-ds-back]').click();await p.waitForTimeout(700);
  let t=await tot(p);assert.equal(t.suitDue,1800);assert.equal(t.shipDue,240);assert.equal(t.refundDue,600);
  assert.match(await row(p,'E_0').innerText(),/Supplier took it back/);assert.ok((await item(p,'E')).dsBackDate);
  const r=be.sheets.Invoices.find(x=>x.id==='E'),a=typeof r.itemsArr==='string'?JSON.parse(r.itemsArr):r.itemsArr;assert.ok(a[0].dsBackDate);assert.ok(r.invUpdatedAt>T0);
  await p.reload();await p.waitForTimeout(1500);await waitIdle(p,60000);await p.evaluate(()=>{showSubPage('dsreport');_dsOpen=new Set(['paid','dues','all','void','filt']);renderDSReport();});
  assert.equal((await tot(p)).suitDue,1800);
  await row(p,'E_0').locator('[data-ds-back]').click();t=await tot(p);assert.equal(t.suitDue,2400);assert.equal((await item(p,'E')).dsBackDate,'');
});
run('Paid suit taken back: refund due, then Refund received clears it, undo brings it back',async p=>{
  await row(p,'G_0').locator('[data-ds-back]').click();let t=await tot(p);assert.equal(t.refundDue,1200);assert.equal(t.suitPaid,0);
  await row(p,'G_0').locator('[data-ds-refund]').click();t=await tot(p);assert.equal(t.refundDue,600);assert.match(await row(p,'G_0').innerText(),/Refund received/);
  assert.equal((await item(p,'G')).dsPaid,true,'what was paid stays on record');
  await row(p,'G_0').locator('[data-ds-refund]').click();assert.equal((await tot(p)).refundDue,1200);
  await row(p,'F_0').locator('[data-ds-refund]').click();assert.equal((await tot(p)).refundDue,600);
});
run('Paying from the list: suit and shipping buttons and bulk mark work; released suits cannot be ticked',async p=>{
  await p.click('[data-ds-suit="E_0"]');assert.equal((await item(p,'E')).dsPaid,true);await p.click('[data-ds-ship="E_0"]');assert.equal((await item(p,'E')).dsShipPaid,true);
  await p.evaluate(()=>toggleDSSelectMode());assert.equal(await row(p,'B_0').locator('input[type=checkbox]').count(),0);
  await row(p,'C_0').locator('input[type=checkbox]').check();await p.evaluate(()=>bulkDSMarkPaid());await p.click('#confirm-modal-ok');assert.equal((await item(p,'C')).dsPaid,true);
});
run('Status change: back to Active counts again; cancelling afresh starts with no old marks',async p=>{
  await row(p,'E_0').locator('[data-ds-back]').click();
  await p.evaluate(()=>{_applyInvoiceStatus(invoices.find(x=>x.id==='E'),'Active');renderDSReport();});
  let t=await tot(p);assert.equal(t.saleTotal,2000);assert.equal(t.suitDue,2400);
  await p.evaluate(()=>{_applyInvoiceStatus(invoices.find(x=>x.id==='E'),'Returned');renderDSReport();});
  assert.equal((await item(p,'E')).dsBackDate,'');assert.equal((await tot(p)).suitDue,2400);
});
run('Marked shipped or delivered by hand counts as sent even with no tracking number',async p=>{
  const r=await p.evaluate(()=>Object.fromEntries(_dsRows().map(r=>[r.inv.id,r.unsent])));assert.deepEqual(r,{A:false,B:false,C:true,E:false});
},()=>[inv('A',[ds()],{...NP,...CAN,isShipped:true}),inv('B',[ds()],{...NP,...CAN,deliveredManual:true}),inv('C',[ds()],{...NP,...CAN,dispatchMethod:'hand'}),inv('E',[ds()],{...NP,...RET,dispatchMethod:'hand'})]);
run('Shipping dues tab: never-posted bills are not listed; posted ones stay, labelled',async p=>{
  await p.click('#dsd-show-all');
  const k=await p.$$eval('[data-dsd-row]',e=>e.map(x=>x.dataset.dsdRow[0]).sort().join(''));assert.equal(k,'ACEGI');assert.match(await p.locator('[data-dsd-row="E|S1"]').innerText(),/Returned bill/);
});
run('Excel: status and refund shown, no sale or profit for cancelled and returned',async p=>{
  const c=await p.evaluate(async()=>{let b;window.vcSaveFile=x=>{b=x;};exportDSExcel();return(await b.text()).split('\n').map(l=>l.split(','));});
  const g=(id,h)=>c.find(x=>x[0]==='INV-'+id)[c[0].indexOf(h)];
  assert.equal(g('A','Sale Price'),'1000');assert.equal(g('A','Bill Status'),'Active');assert.equal(g('E','Sale Price'),'');assert.equal(g('E','Profit'),'-70');assert.equal(g('E','Owed'),'670');
  assert.equal(g('B','Suit Status'),'Nothing due');assert.equal(g('B','Owed'),'0');assert.equal(g('B','Shipping Status'),'Nothing due');assert.equal(g('F','Suit Status'),'Refund due');assert.equal(g('F','Refund Due'),'600');assert.equal(g('F','Bill Status'),'Cancelled');
});
run('No cancelled bills: no extra list; only cancelled bills: normal list says so',async p=>{
  assert.equal(await p.locator('#ds-void-card').count(),0);assert.doesNotMatch(await card(p),/Refund|cancelled/i);
  await p.evaluate(()=>{invoices[0].invoiceStatus='Returned';renderDSReport();});assert.equal(await p.locator('[data-ds-void]').count(),1);assert.equal((await tot(p)).saleTotal,0);
},()=>[INVS()[0]]);
for(const [n,vp] of [['phone',{width:390,height:844}],['small phone',{width:320,height:640}],['computer',{width:1366,height:768}]])run('Layout on '+n,async p=>{
  const o=await p.evaluate(()=>[document.documentElement.scrollWidth-innerWidth,[...document.querySelectorAll('#ds-void-card *')].filter(x=>x.getBoundingClientRect().right>innerWidth+1).length,Math.min(...[...document.querySelectorAll('#ds-void-card button')].map(x=>x.getBoundingClientRect().height))]);
  assert.ok(o[0]<=0);assert.equal(o[1],0);assert.ok(o[2]>=(vp.width>1000?28:32),'tap size '+o[2]);
  if(process.env.SHOTS){await p.evaluate(()=>document.getElementById('ds-void-card').scrollIntoView());await p.waitForTimeout(600);await p.screenshot({path:process.env.SHOTS+'/void_'+n.replace(' ','_')+'.png'});}
},null,vp);
run('Security: hostile ids, names and marks run nothing; the new buttons still work',async p=>{
  await p.evaluate(()=>{window.__x=undefined;showSubPage('dsreport');_dsOpen=new Set(['paid','dues','all','void','filt']);renderDSReport();});const n=await p.locator('[data-ds-back]').count();assert.equal(n,2);
  await p.locator('[data-ds-back]').nth(0).click();await p.locator('[data-ds-back]').nth(1).click();await p.waitForTimeout(300);
  assert.equal(await p.evaluate(()=>window.__x),undefined);assert.equal(await p.locator('#ds-report-content img').count(),0);
  assert.equal(await p.evaluate(()=>{_dsMark('nope',0,'dsBackDate');_dsMark(invoices[0].id,99,'dsBackDate');_dsMark(invoices[0].id,0,'costPrice');return expandItems(invoices[0].itemsArr)[0].costPrice;}),600);
},()=>{const X='"><img src=x onerror="window.__x=1">',Q="');window.__x=2;//\\";return[inv(Q,[ds({desc:X,dsSupName:X})],{invNo:X,custName:X,...RET,shippingCost:5}),inv("a_b'c",[ds({dsBackDate:X,dsPaid:true,dsRefundDate:X})],{...RET,shippingCost:5})];});
(async()=>{let p=0,f=0;const only=process.env.ONLY;for(const t of tests){if(only&&!t.n.includes(only))continue;try{await t.f();p++;console.log('PASS '+t.n);}catch(e){f++;console.log('FAIL '+t.n+'\n   '+String(e.message).slice(0,500));}}console.log(p+' passed, '+f+' failed');process.exit(f?1:0);})();
