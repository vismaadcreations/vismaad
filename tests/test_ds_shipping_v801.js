// Dropship report v15.1.0: separate suit and shipping paid marks, shipping owed = real courier cost, Shipping dues list.
const {makeBackend,openApp,waitIdle}=require('./harness');
const assert=require('assert');const path=require('path');const fs=require('fs');
const XLSX_LOCAL=path.join(__dirname,'vendor','xlsx.full.min.js');
const NOW=Date.now(),iso=ms=>new Date(ms).toISOString();
const D=n=>new Date(NOW-n*864e5).toISOString().slice(0,10);
const T0=iso(NOW-3600e3);
const it=(o)=>Object.assign({prodNo:'',desc:'Suit',hsn:'540754',qty:1,unitPrice:1000,costPrice:600,discType:'rs',discVal:'',disc:0},o||{});
const ds=(o)=>it(Object.assign({dsSupId:'S1',dsSupName:'Amrit Textiles',dsDate:D(2),dsPaid:false,dsPaidDate:'',dsUpfront:false},o||{}));
function inv(id,items,o){return Object.assign({id,invNo:'INV-'+id,invDate:D(2),grandTotal:1050,shipping:50,shippingCost:0,discount:0,invoiceStatus:'Active',custName:'Cust '+id,custState:'Punjab',
  dispatchMethod:'indiapost',tracking:'CP'+String(100000000+id.charCodeAt(0))+'IN',itemsArr:items,updatedAt:T0,invUpdatedAt:T0},o||{});}
const INVS=()=>[
  inv('A',[ds()],{shippingCost:107.44}),                                             // suit due, shipping due
  inv('B',[ds({dsPaid:true,dsPaidDate:D(1)})],{shippingCost:90}),                    // OLD Paid bill: shipping starts settled
  inv('C',[ds({dsUpfront:true})],{shippingCost:80}),                                 // OLD Upfront bill: same
  inv('E',[ds({qty:2})],{shippingCost:120}),                                         // 2 pieces on one line: 120, not 240
  inv('F',[ds({qty:2}),it()],{shippingCost:100}),                                    // mixed with own suit: 2 of 3 pieces
  inv('G',[ds()],{shippingCost:0}),                                                  // waiting for tariff
  inv('H',[ds()],{shippingCost:0,tracking:''}),                                      // not posted yet
  inv('J',[ds()],{shippingCost:0,tracking:'',dispatchMethod:'hand'}),                // no courier
  inv('K',[ds({dsSupId:'S2',dsSupName:'Bala & Co'}),ds()],{shippingCost:99.99}),     // two suppliers on one bill
  inv('L',[it()],{shippingCost:70}),                                                 // own suit: never listed
  inv('M',[ds({costPrice:0})],{shippingCost:60}),                                    // no suit cost: shipping still counted
];
const tests=[];const T=(n,f)=>tests.push({n,f});
async function start(vp,invs){
  const sd={vc_inv:invs||INVS(),vc_sup:[{id:'S1',name:'Amrit Textiles',updatedAt:T0},{id:'S2',name:'Bala & Co',updatedAt:T0}]};
  const be=makeBackend();be.sheets.Invoices=sd.vc_inv.map(x=>JSON.parse(JSON.stringify(x)));be.sheets.Suppliers=sd.vc_sup.slice();
  const page=await openApp(be,sd);
  await page.route(/cdn\.sheetjs\.com/,r=>r.fulfill({path:XLSX_LOCAL,headers:{'Content-Type':'application/javascript','Access-Control-Allow-Origin':'*'}}));
  if(vp)await page.setViewportSize(vp);
  await page.waitForTimeout(1500);await waitIdle(page,60000);
  await page.evaluate(()=>showSubPage('dsreport'));
  return{be,page};
}
const item=(page,id,i)=>page.evaluate(([id,i])=>expandItems(invoices.find(x=>x.id===id).itemsArr)[i||0],[id,i]);
const card=(page,s)=>page.locator('[data-ds-sup="'+s+'"]').innerText();
const near=(a,b,m)=>assert.ok(Math.abs(a-b)<0.005,(m||'')+' got '+a+' want '+b);

T('Unit: old Paid and Upfront lines start with shipping paid; a stored mark always wins',async()=>{
  const {page}=await start();
  try{
    const r=await page.evaluate(()=>{const f=o=>{const x=expandItems([o])[0];return[x.dsShipPaid,x.dsShipPaidDate];};return[
      f({dsSupId:'S'}),f({dsSupId:'S',dsPaid:true,dsPaidDate:'2026-12-01'}),f({dsSupId:'S',dsUpfront:true}),
      f({dsSupId:'S',dsPaid:true,dsPaidDate:'2026-12-01',dsShipPaid:false}),f({dsSupId:'S',dsShipPaid:true,dsShipPaidDate:'2026-12-05'}),
      f({dsSupId:'S',dsShipPaid:'false',dsPaid:true}),f({dsSupId:'S',dsShipPaid:'true'}),f({dsPaid:true})];});
    assert.deepEqual(r,[[false,''],[true,'2026-12-01'],[true,''],[false,''],[true,'2026-12-05'],[false,''],[true,''],[false,'']]);
  }finally{await page.close2();}
});
T('Unit: shipping is split by pieces and always adds up to the exact amount',async()=>{
  const {page}=await start();
  try{
    const r=await page.evaluate(()=>[
      _dsSplit(120,[2]),_dsSplit(100,[1,1,1]),_dsSplit(100,[2,1]),_dsSplit(0,[1,1]),_dsSplit(0.01,[1,1]),_dsSplit('abc',[1]),_dsSplit(-5,[1]),_dsSplit(50,[]),_dsSplit(107.44,[1,3,2])]);
    assert.deepEqual(r[0],[120]);near(r[1].reduce((a,b)=>a+b,0),100);near(r[2][0],66.67);near(r[2][1],33.33);
    assert.deepEqual(r[3],[0,0]);near(r[4][0]+r[4][1],0.01);assert.deepEqual(r[5],[0]);assert.deepEqual(r[6],[0]);assert.deepEqual(r[7],[]);
    near(r[8].reduce((a,b)=>a+b,0),107.44);
  }finally{await page.close2();}
});
T('Supplier card: suits due, shipping due and total, from the real courier cost',async()=>{
  const {page}=await start();
  try{
    const s=await page.evaluate(()=>_dsTotals(_dsRows()));
    // S1 suits due: A600 E1200 F1200 G600 H600 J600 K600 (M has no cost) = 5400 ; paid B600 C600
    near(s.S1.suitDue,5400);near(s.S1.suitPaid,1200);
    // shipping due: A107.44 E120 F66.67 K half of 99.99 M60 ; paid B90 C80
    const k=await page.evaluate(()=>_dsRows().filter(r=>r.inv.id==='K').map(r=>r.shipOwed));near(k[0]+k[1],99.99);
    near(s.S1.shipDue,107.44+120+66.67+k[1]+60);near(s.S1.shipPaid,170);near(s.S2.shipDue,k[0]);near(s.S2.suitDue,600);
    assert.equal(s.S1.waiting,1);assert.equal(s.S1.missingCost,1);
    const t=await card(page,'S1');
    assert.match(t,/Suits due[\s\S]*₹5,400\.00/);assert.match(t,/Shipping due[\s\S]*₹404\.1/);assert.match(t,/Total due[\s\S]*₹5,804\.1/);assert.match(t,/1 bill waiting for tariff/);
    assert.deepEqual(page.errors,[]);
  }finally{await page.close2();}
});
T('Suit and shipping are marked separately, with own dates, and reach the sheet',async()=>{
  const {be,page}=await start();
  try{
    await page.click('[data-ds-suit="A_0"]');await page.waitForTimeout(600);
    let a=await item(page,'A');assert.equal(a.dsPaid,true);assert.ok(a.dsPaidDate);assert.equal(a.dsShipPaid,false,'paying the suit leaves shipping due');
    await page.click('[data-ds-ship="A_0"]');await page.waitForTimeout(800);
    a=await item(page,'A');assert.equal(a.dsShipPaid,true);assert.ok(a.dsShipPaidDate);
    const row=be.sheets.Invoices.find(x=>x.id==='A');const its=typeof row.itemsArr==='string'?JSON.parse(row.itemsArr):row.itemsArr;
    assert.equal(its[0].dsShipPaid,true);assert.equal(its[0].dsPaid,true);assert.ok(row.invUpdatedAt>T0,'time stamp moves so other devices take the mark');
    // suit Paid -> Upfront -> Unpaid never touches shipping
    await page.click('[data-ds-suit="A_0"]');await page.click('[data-ds-suit="A_0"]');
    a=await item(page,'A');assert.equal(a.dsPaid,false);assert.equal(a.dsUpfront,false);assert.equal(a.dsShipPaid,true);
    // old Paid bill, one tap makes shipping due, and un-paying the suit keeps that
    await page.click('[data-ds-ship="B_0"]');let b=await item(page,'B');assert.equal(b.dsShipPaid,false);assert.equal(b.dsShipPaidDate,'');assert.equal(b.dsPaid,true);
  }finally{await page.close2();}
});
T('Marks survive a reload and a newer copy from another device',async()=>{
  const {be,page}=await start();
  try{
    await page.click('[data-ds-ship="A_0"]');await page.waitForTimeout(800);
    const row=be.sheets.Invoices.find(x=>x.id==='E');const its=(typeof row.itemsArr==='string'?JSON.parse(row.itemsArr):row.itemsArr).map(x=>Object.assign({},x,{dsShipPaid:true,dsShipPaidDate:D(0)}));
    row.itemsArr=JSON.stringify(its);row.invUpdatedAt=iso(Date.now()+5000);row.updatedAt=row.invUpdatedAt;
    await page.reload();await page.waitForTimeout(1500);await waitIdle(page,60000);
    assert.equal((await item(page,'A')).dsShipPaid,true);assert.equal((await item(page,'E')).dsShipPaid,true);
  }finally{await page.close2();}
});
T('Bulk mark suits paid leaves shipping due',async()=>{
  const {page}=await start();
  try{
    await page.evaluate(()=>{toggleDSSelectMode();toggleDSSelect('A_0',true);toggleDSSelect('E_0',true);bulkDSMarkPaid();});await page.click('#confirm-modal-ok');
    for(const id of['A','E']){const a=await item(page,id);assert.equal(a.dsPaid,true);assert.equal(a.dsShipPaid,false);}
  }finally{await page.close2();}
});
T('Shipping dues list: due, waiting, mixed flag; tick several and mark paid on a chosen date',async()=>{
  const {page}=await start();
  try{
    await page.click('#dsd-tab-dues');
    const ids=()=>page.$$eval('[data-dsd-row]',e=>e.map(x=>x.dataset.dsdRow));
    assert.deepEqual((await ids()).sort(),['A|S1','E|S1','F|S1','G|S1','H|S1','K|S1','K|S2','M|S1'],'paid, own and hand-delivered bills are not in Due');
    const txt=k=>page.locator('[data-dsd-row="'+k+'"]').innerText();
    assert.match(await txt('A|S1'),/INV-A[\s\S]*Cust A[\s\S]*CP100000065IN[\s\S]*₹107\.44/);assert.match(await txt('E|S1'),/₹120\.00/);
    assert.match(await txt('F|S1'),/₹66\.67/);assert.match(await txt('F|S1'),/Mixed bill/i);assert.match(await txt('G|S1'),/Waiting for tariff/i);assert.match(await txt('H|S1'),/Not posted yet/i);
    assert.doesNotMatch(await txt('G|S1'),/₹0/);
    await page.fill('#dsd-paid-on',D(3));
    await page.check('[data-dsd-tick="A|S1"]');await page.check('[data-dsd-tick="E|S1"]');
    assert.match(await page.locator('#dsd-mark').innerText(),/2.*₹227\.44/);
    await page.click('#dsd-mark');
    for(const id of['A','E']){const a=await item(page,id);assert.equal(a.dsShipPaid,true);assert.equal(a.dsShipPaidDate,D(3));assert.equal(a.dsPaid,false);}
    assert.equal((await ids()).length,6);
    await page.click('#dsd-show-paid');assert.deepEqual((await ids()).sort(),['A|S1','B|S1','C|S1','E|S1']);
    await page.click('[data-dsd-row="A|S1"] [data-dsd-toggle]');assert.equal((await item(page,'A')).dsShipPaid,false);
    assert.deepEqual(page.errors,[]);
  }finally{await page.close2();}
});
T('Select all takes only bills with a known amount; two suppliers on one bill are marked apart; hidden ticks are dropped',async()=>{
  const {page}=await start();
  try{
    await page.click('#dsd-tab-dues');await page.click('#dsd-all');
    assert.equal(await page.isChecked('[data-dsd-tick="G|S1"]'),false);assert.equal(await page.isChecked('[data-dsd-tick="K|S2"]'),true);
    await page.selectOption('#ds-sup','S2');
    assert.equal((await page.$$('[data-dsd-row]')).length,1);assert.equal(await page.locator('#dsd-mark').count(),0,'ticks cleared when the list changes');
    await page.click('#dsd-all');await page.click('#dsd-mark');
    assert.equal((await item(page,'K',0)).dsShipPaid,true);assert.equal((await item(page,'K',1)).dsShipPaid,false);assert.equal((await item(page,'A')).dsShipPaid,false);
  }finally{await page.close2();}
});
T('Bill with one line paid and one due shows only the part still due',async()=>{
  const {page}=await start(null,[inv('A',[ds({dsPaid:true}),ds()],{shippingCost:100})]);
  try{
    await page.click('#dsd-tab-dues');const t=await page.locator('[data-dsd-row="A|S1"]').innerText();
    assert.match(t,/₹50\.00/);assert.match(t,/Part paid/i);
    await page.click('[data-dsd-row="A|S1"] [data-dsd-toggle]');assert.equal((await item(page,'A',1)).dsShipPaid,true);
  }finally{await page.close2();}
});
T('Cancelled and returned bills are labelled, not hidden',async()=>{
  const {page}=await start(null,[inv('A',[ds()],{shippingCost:100,invoiceStatus:'Cancelled'}),inv('B',[ds()],{shippingCost:80,invoiceStatus:'Returned'})]);
  try{
    await page.click('#dsd-tab-dues');
    assert.match(await page.locator('[data-dsd-row="A|S1"]').innerText(),/Cancelled/);assert.match(await page.locator('[data-dsd-row="B|S1"]').innerText(),/Returned/);
  }finally{await page.close2();}
});
T('Excel: Shipping dues file has real numbers and matches the list; the full report has both statuses',async()=>{
  const {page}=await start();
  try{
    await page.evaluate(()=>{window._saved=[];window.vcSaveFile=(b,n)=>_saved.push([b,n]);});
    await page.click('#dsd-tab-dues');await page.click('#dsd-xlsx');await page.waitForFunction(()=>_saved.length===1);
    const rows=await page.evaluate(async()=>{const w=XLSX.read(await _saved[0][0].arrayBuffer());return XLSX.utils.sheet_to_json(w.Sheets[w.SheetNames[0]]);});
    const a=rows.find(r=>r.Bill==='INV-A');assert.equal(a['Shipping cost'],107.44);assert.equal(a.Status,'Due');assert.equal(a.Tracking,'CP100000065IN');
    assert.equal(rows.find(r=>r.Bill==='INV-G').Status,'Waiting for tariff');
    const tot=rows[rows.length-1];assert.match(String(tot.Bill||tot.Supplier),/Total/);
    near(tot['Still due'],await page.evaluate(()=>Object.values(_dsTotals(_dsRows())).reduce((s,x)=>s+x.shipDue,0)));
    await page.click('#dsd-tab-art');await page.evaluate(()=>exportDSExcel());
    const csv=await page.evaluate(()=>_saved[1][0].text());const L=csv.split('\n'),h=L[0].split(',');
    const b=L.find(x=>x.startsWith('INV-A,')).split(',');
    assert.equal(b[h.indexOf('Owed')],'707.44');assert.equal(b[h.indexOf('Suit Status')],'Unpaid');assert.equal(b[h.indexOf('Shipping Status')],'Due');
    assert.equal(L.find(x=>x.startsWith('INV-E,')).split(',')[h.indexOf('Courier Cost')],'120');
  }finally{await page.close2();}
});
T('Edit bill window: Shipping paid tick is separate from Suit paid; removing DS clears it',async()=>{
  const {page}=await start();
  try{
    const r=await page.evaluate(()=>{updateEditDSItem('A',0,'dsPaid',true);const a=expandItems(invoices.find(x=>x.id==='A').itemsArr)[0];
      updateEditDSItem('A',0,'dsShipPaid',true);const b=expandItems(invoices.find(x=>x.id==='A').itemsArr)[0];
      toggleEditDSItem('A',0,false);toggleEditDSItem('A',0,true);const c=expandItems(invoices.find(x=>x.id==='A').itemsArr)[0];return[a,b,c];});
    assert.equal(r[0].dsShipPaid,false);assert.equal(r[1].dsShipPaid,true);assert.ok(r[1].dsShipPaidDate);assert.equal(r[2].dsShipPaid,false);assert.equal(r[2].dsShipPaidDate,'');
    await page.evaluate(()=>{showSubPage('sales');renderSales();editInvoiceByIdx(salesFiltered.findIndex(x=>x.id==='E'));});
    assert.match(await page.locator('#edit-modal').innerText(),/Shipping paid/);
  }finally{await page.close2();}
});
for(const [n,vp] of [['phone',{width:390,height:844}],['small phone',{width:320,height:640}],['computer',{width:1366,height:768}]])T('Layout: no sideways scroll on '+n,async()=>{
  const {page}=await start(vp);
  try{
    for(const tab of['#dsd-tab-art','#dsd-tab-dues']){
      await page.click(tab);const o=await page.evaluate(()=>document.documentElement.scrollWidth-innerWidth);assert.ok(o<=0,tab+' overflow '+o);
      const out=await page.$$eval('#ds-report-content button,#ds-report-content [data-dsd-row]',(e)=>e.filter(x=>!x.closest('.ds-scroll')&&x.getBoundingClientRect().right>innerWidth+1).length);assert.equal(out,0);
      if(process.env.SHOTS&&tab==='#dsd-tab-dues')await page.locator('#dsd-xlsx').scrollIntoViewIfNeeded().then(()=>page.evaluate(()=>document.querySelector('[data-dsd-row]').scrollIntoView({block:'center'})));if(process.env.SHOTS)await page.screenshot({path:process.env.SHOTS+'/'+n.replace(' ','_')+tab.slice(1)+'.png',fullPage:true});
    }
  }finally{await page.close2();}
});
T('Security: hostile names, numbers and ids run nothing and break nothing',async()=>{
  const X='"><img src=x onerror="window.__x=1">';const Q="');window.__x=2;//";
  const {page}=await start(null,[
    inv('A',[ds({dsSupId:X,dsSupName:X,desc:X})],{custName:X,invNo:X,tracking:X,shippingCost:'1e9'}),
    inv('B',[ds({dsSupId:Q,dsSupName:Q})],{custName:'=HYPERLINK("http://x")',invNo:Q,tracking:Q,shippingCost:'junk'}),
    inv('C',[ds({dsSupId:'__proto__',dsSupName:'p'}),null,5],{shippingCost:-9}),
    inv("a_b'c",[ds()],{shippingCost:40}),inv('E',[],{itemsArr:'broken'}),
  ]);
  try{
    assert.ok(await page.$('#dsd-tab-dues'),'page draws');
    await page.evaluate(()=>{window.__x=undefined;showSubPage('dsreport');}); // Dashboard has its own open finding (bill no. in dash-orders); this test is about the Dropship Report
    await page.waitForTimeout(300);assert.equal(await page.evaluate(()=>window.__x),undefined,'articles tab');
    await page.click('#dsd-tab-dues');await page.click('#dsd-show-all');
    for(const t of await page.$$('[data-dsd-row] [data-dsd-toggle]').then(a=>a.length?[...a.keys()]:[]))await page.locator('[data-dsd-toggle]').nth(t).click();
    assert.equal((await item(page,"a_b'c")).dsShipPaid,true,'odd ids still work');
    await page.click('#dsd-tab-art');await page.waitForTimeout(200);
    assert.equal(await page.evaluate(()=>window.__x),undefined);assert.equal(await page.evaluate(()=>({}).suitDue),undefined);assert.deepEqual(page.errors,[]);
  }finally{await page.close2();}
});
(async()=>{let p=0,f=0;const only=process.env.ONLY;for(const t of tests){if(only&&!t.n.includes(only))continue;try{await t.f();p++;console.log('PASS '+t.n);}catch(e){f++;console.log('FAIL '+t.n+'\n   '+String(e.message).slice(0,700));}}console.log(p+' passed, '+f+' failed');process.exit(f?1:0);})();
