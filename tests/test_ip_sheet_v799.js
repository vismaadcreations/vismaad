// India Post results sheet: latest event/time/place, booking office, booking ref, destination, tariff -> actual shipping cost, amber marks, Download all.
const {makeBackend,openApp,waitIdle}=require('./harness');
const assert=require('assert');const path=require('path');
const XLSX_LOCAL=path.join(__dirname,'vendor','xlsx.full.min.js');
const NOW=Date.now(),iso=ms=>new Date(ms).toISOString();
const D=n=>new Date(NOW-n*864e5).toISOString().slice(0,10);
const T0=iso(NOW-3600e3);
function inv(id,no,date,tracking,extra){return Object.assign({id,invNo:no,invDate:date,grandTotal:1000,shipping:50,shippingCost:0,discount:0,invoiceStatus:'Active',custName:'C'+id,custState:'Punjab',
  dispatchMethod:'indiapost',tracking,itemsArr:[{id:1,prodNo:'',desc:'Suit',hsn:'540754',qty:1,unitPrice:1000,discType:'rs',discVal:'',disc:0}],updatedAt:T0,invUpdatedAt:T0},extra||{});}
const INVS=[
  inv('A','INV-A',D(1),'CP111111111IN'),                                   // empty cost: filled
  inv('B','INV-B',D(2),'CP222222222IN',{shippingCost:90}),                 // typed 90, India Post says 105.25: overridden
  inv('C','INV-C',D(3),'CP333333331IN, CP333333332IN',{shippingCost:7}),   // two parcels: added
  inv('E','INV-E',D(4),'CP444444441IN, CP444444442IN',{shippingCost:55}),  // one parcel has no tariff: not touched
  inv('F','INV-F',D(5),'CP555555555IN',{shippingCost:60}),                 // no tariff: kept, amber
  inv('G','INV-G',D(6),'CP666666666IN',{shippingCost:70}),                 // already Delivered: later file in transit still gives tariff
  inv('H','INV-H',D(7),'CP777777777IN, 7D132636790',{shippingCost:80}),    // mixed couriers: not touched
  inv('X','INV-X',D(8),'CP888888888IN',{invoiceStatus:'Cancelled',shippingCost:0}),
];
const TD={CP666666666IN:{status:'Delivered',deliveredOn:D(1),updatedAt:iso(NOW-864e5)}};
// exact headers and value shapes of India Post's file of 21-12-2026 (numbers here are made up)
const HDR=['Article Number','Service Type','Booked On','Booking Office','Destination','Status','Latest Event','Latest Event On','Latest Location','Tariff','Booking Ref'];
const R=(no,dest,st,ev,on,loc,tar,ref)=>[no,'Parcel','18/12/2026 11:53:13','Govt Printing Press SO',dest,st,ev,on,loc,tar,ref||'1600400000000408'];
const ROWS=[
  R('CP111111111IN','Dehradun','In Transit','Dispatched','02/12/2026 06:30:54','Ambala TMO','₹105.25'),
  R('CP222222222IN','Delhi','Delivered','Delivered (Addressee)','05/12/2026 15:42:03','Karol Bagh SO','₹105.25'),
  R('CP333333331IN','Mumbai','In Transit','Dispatched','20/12/2026 09:00:00','Mumbai NSH','₹118.00'),
  R('CP333333332IN','Mumbai','In Transit','Dispatched','20/12/2026 09:00:00','Mumbai NSH','₹118.00'),
  R('CP444444441IN','Pune','In Transit','Dispatched','20/12/2026 09:00:00','Pune NSH','₹100.00'),
  R('CP444444442IN','Pune','In Transit','','','',''),
  R('CP555555555IN','Jaipur','In Transit','Dispatched','20/12/2026 09:00:00','Jaipur RMS','N/A'),
  R('CP666666666IN','Agra','In Transit','Dispatched','20/12/2026 09:00:00','Agra RMS','₹91.50'),
  R('CP777777777IN','Agra','In Transit','Dispatched','20/12/2026 09:00:00','Agra RMS','₹91.50'),
  R('CP888888888IN','Agra','In Transit','Dispatched','20/12/2026 09:00:00','Agra RMS','₹99.00'),
];
const tests=[];const T=(n,f)=>tests.push({n,f});
async function start(vp,sd){
  sd=sd||{vc_inv:INVS.map(x=>Object.assign({},x)),vc_tracking:TD};
  const be=makeBackend();
  be.sheets.Invoices=sd.vc_inv.map(x=>Object.assign({},x));
  be.sheets.Tracking=Object.entries(sd.vc_tracking).map(([k,v])=>Object.assign({id:k},v));
  const page=await openApp(be,sd);
  await page.route(/cdn\.sheetjs\.com/,r=>r.fulfill({path:XLSX_LOCAL,headers:{'Content-Type':'application/javascript','Access-Control-Allow-Origin':'*'}}));
  if(vp)await page.setViewportSize(vp);
  await page.waitForTimeout(1500);await waitIdle(page,60000);
  return{be,page};
}
async function importRows(page,hdr,rows,opt){
  return page.evaluate(async([h,rows,opt])=>{
    await new Promise(r=>ensureXLSX(r));
    const ws=XLSX.utils.aoa_to_sheet([h].concat(rows));const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,'Sheet1');
    return vcIpImportFile(new File([XLSX.write(wb,{type:'array',bookType:'xlsx'})],'res.xlsx'),opt||{auto:false});
  },[hdr,rows,opt]);
}
T('Unit: column finder reads both the old and the new India Post headers',async()=>{
  const {page}=await start();
  try{
    const r=await page.evaluate(([h])=>[_vcIpCols(h),_vcIpCols(['Article Number','Article Type','Booked At','Booked On','Destination','Status','Last Event'])],[HDR]);
    assert.deepEqual(r[0],{article:'Article Number',type:'Service Type',at:'Booking Office',on:'Booked On',ref:'Booking Ref',dest:'Destination',status:'Status',event:'Latest Event',eventOn:'Latest Event On',loc:'Latest Location',tariff:'Tariff'});
    assert.equal(r[1].event,'Last Event');assert.equal(r[1].eventOn,'');assert.equal(r[1].tariff,'');
  }finally{await page.close2();}
});
T('Unit: tariff text to rupees; blanks and N/A are missing, not zero',async()=>{
  const {page}=await start();
  try{
    const r=await page.evaluate(()=>['105.25',105.25,'₹ 1,118.00','Rs. 99','N/A','','-',0,null,'abc',-5].map(_vcIpTariff));
    assert.deepEqual(r,[105.25,105.25,1118,99,null,null,null,null,null,null,null]);
  }finally{await page.close2();}
});
T('Tariff fills and overrides "Actual shipping cost"; two parcels are added; partial, mixed-courier and no-tariff bills are left alone',async()=>{
  const {page,be}=await start();
  try{
    await page.evaluate(()=>showSubPage('tracking'));
    await importRows(page,HDR,ROWS);await page.waitForTimeout(1500);
    const r=await page.evaluate(()=>Object.fromEntries(invoices.map(i=>[i.id,i.shippingCost])));
    assert.equal(r.A,105.25);assert.equal(r.B,105.25,'India Post wins over typed 90');assert.equal(r.C,236);
    assert.equal(r.E,55,'one parcel without tariff: not changed');assert.equal(r.F,60,'no tariff: kept');
    assert.equal(r.G,91.5,'Delivered parcel still gives its tariff');assert.equal(r.H,80,'other courier on the bill: not changed');
    const st=await page.evaluate(()=>tdGet('CP666666666IN').status);assert.equal(st,'Delivered','Delivered never changed back');
    await page.waitForFunction(()=>_trkUploadPending===0,null,{timeout:20000});await page.waitForTimeout(500);
    const row=be.sheets.Invoices.find(x=>x.id==='B');assert.equal(+row.shippingCost,105.25,'saved to the sheet');
    const tr=be.sheets.Tracking.find(x=>x.id==='CP111111111IN');
    assert.equal(+tr.tariff,105.25);assert.equal(tr.bookingRef,'Ref 1600400000000408');assert.equal(tr.lastEventTime,'2026-12-02T01:00:54.000Z','2 December, not 12 February');assert.equal(be.sheets.Tracking.find(x=>x.id==='CP222222222IN').deliveredOn,'2026-12-05','real delivery date');assert.equal(+be.sheets.Invoices.find(x=>x.id==='X').shippingCost,99,'cancelled bill: postage was still paid');assert.equal(tr.lastEventLocation,'Ambala TMO');
    // importing the same file again changes nothing on bills
    const before=await page.evaluate(()=>invoices.map(i=>i.invUpdatedAt).join());
    await importRows(page,HDR,ROWS);await page.waitForTimeout(800);
    assert.equal(await page.evaluate(()=>invoices.map(i=>i.invUpdatedAt).join()),before,'no needless re-saves');
    assert.deepEqual(page.errors,[]);
  }finally{await page.close2();}
});
T('Another device gets the new details from the sheet',async()=>{
  const sd={vc_inv:INVS.map(x=>Object.assign({},x)),vc_tracking:{}};
  const be=makeBackend();be.sheets.Invoices=sd.vc_inv.map(x=>Object.assign({},x));
  be.sheets.Tracking=[{id:'CP111111111IN',status:'In Transit',tariff:'105.25',bookingRef:'Ref 1600400000000408',lastEvent:'Item Dispatched',lastEventTime:'2026-12-02T01:00:54.000Z',lastEventLocation:'Ambala TMO',bookedAt:'Patiala HO',updatedAt:iso(NOW)}];
  const page2=await openApp(be,sd);
  try{
    await page2.waitForTimeout(1500);await waitIdle(page2,60000);
    const t=await page2.evaluate(()=>tdGet('CP111111111IN'));
    assert.equal(+t.tariff,105.25);assert.equal(t.bookingRef,'Ref 1600400000000408');assert.equal(t.lastEventLocation,'Ambala TMO');
  }finally{await page2.close2();}
});
for(const [label,vp] of [['phone',{width:390,height:844}],['computer',{width:1280,height:800}]]){
  T('Tracking page ('+label+') shows latest event, time, place, booking office, ref, tariff; amber marks where missing',async()=>{
    const {page}=await start(vp);
    try{
      await page.evaluate(()=>showSubPage('tracking'));await page.waitForTimeout(300);
      await importRows(page,HDR,ROWS);await page.waitForTimeout(800);
      for(const b of await page.locator('#tracking-results-area .vsh').all())await b.click();
      const txt=await page.locator('#tracking-results-area').innerText();
      assert.match(txt,/Left Ambala/);assert.match(txt,/02-12-2026, 6:30 am/);
      assert.match(txt,/Booked\s+Govt Printing Press SO/);assert.match(txt,/Ref 1600400000000408/);assert.match(txt,/Postage\s+₹105\.25/);assert.match(txt,/Going to\s+Dehradun/);
      assert.match(txt,/No tariff in sheet/);assert.match(txt,/No latest event/);
      await page.click('#ipt-chg .ic-h');const box=await page.locator('#ipt-chg').innerText();
      assert.match(box,/5 shipping costs updated from India Post/);assert.match(box,/2 with no tariff/);assert.match(box,/1 with no latest event/);
      const over=await page.evaluate(()=>document.documentElement.scrollWidth>window.innerWidth+1);assert.equal(over,false,'no sideways scroll');
      assert.deepEqual(page.errors,[]);
    }finally{await page.close2();}
  });
}
T('One parcel on two active bills is split between them; a cancelled bill gives its parcel to the active one',async()=>{
  const {page}=await start(null,{vc_inv:[inv('P','INV-P',D(1),'CP111111111IN'),inv('Q','INV-Q',D(1),'CP111111111IN'),
    inv('R','INV-R',D(2),'CP222222222IN',{invoiceStatus:'Cancelled',shippingCost:12}),inv('S','INV-S',D(2),'CP222222222IN, CP222222222IN')],vc_tracking:{}});
  try{
    await importRows(page,HDR,[ROWS[0],ROWS[1]]);await page.waitForTimeout(500);
    const r=await page.evaluate(()=>Object.fromEntries(invoices.map(i=>[i.id,i.shippingCost])));
    assert.ok(Math.abs(r.P-52.63)<0.011&&Math.abs(r.Q-52.63)<0.011,JSON.stringify(r));assert.equal(r.R,12);assert.equal(r.S,105.25);
  }finally{await page.close2();}
});
T('Older results file without the new columns: imports as before, keeps a tariff already known, no amber marks',async()=>{
  const {page}=await start();
  try{
    await importRows(page,HDR,[ROWS[0]]);
    await importRows(page,['Article Number','Article Type','Booked At','Booked On','Destination','Status','Last Event'],[['CP111111111IN','Parcel','Patiala','18-12-2026','Dehradun','Delivered','Item delivered'],['CP555555555IN','Parcel','Patiala','18-12-2026','Jaipur','In Transit','Bagged']]);
    const r=await page.evaluate(()=>[tdGet('CP111111111IN'),tdGet('CP555555555IN')]);
    assert.equal(r[0].tariff,105.25);assert.equal(r[0].status,'Delivered');assert.equal(r[0].deliveredOn,new Date().toISOString().slice(0,10));
    assert.equal(r[1].noTariff,'');assert.equal(r[1].noEvent,'');assert.equal(r[1].lastEvent,'Bagged');
  }finally{await page.close2();}
});
T('Text from the sheet is shown as plain text (no code runs)',async()=>{
  const {page}=await start({width:1280,height:800});
  try{
    await page.evaluate(()=>showSubPage('tracking'));await page.waitForTimeout(300);
    const x='<img src=x onerror="window.__xss=1">';
    await importRows(page,HDR,[['CP111111111IN',x,'20/12/2026 10:00:00',x,x,'In Transit',x,x,x,'₹105.25',x]]);
    await page.waitForTimeout(1000);
    assert.equal(await page.evaluate(()=>window.__xss),undefined);
  }finally{await page.close2();}
});
T('Download all: every India Post number on active bills, newest first, in files of 1,000',async()=>{
  const many=[];for(let i=0;i<1203;i++)many.push(inv('N'+i,'INV-N'+i,D(i%700),'CQ'+String(100000000+i)+'IN'));
  many.push(inv('Z','INV-Z',D(0),'CQ999999999IN',{invoiceStatus:'Cancelled'}));
  const td={};for(let i=0;i<1203;i+=2)td['CQ'+String(100000000+i)+'IN']={status:'Delivered',updatedAt:iso(NOW-864e5)};
  const {page}=await start({width:1280,height:800},{vc_inv:many,vc_tracking:td});
  try{
    await page.evaluate(()=>{window.__files=[];window.vcSaveXlsx=(wb,name)=>window.__files.push({name,n:XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{header:1}).length-1,first:XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{header:1})[1][0]});});
    await page.evaluate(()=>showSubPage('tracking'));await page.waitForTimeout(400);
    await page.click('#trk-tools-btn');await page.click('#ipt-all-btn');await page.waitForFunction(()=>window.__files.length>=2,null,{timeout:15000});
    const f=await page.evaluate(()=>window.__files);
    assert.deepEqual(f.map(x=>x.n),[1000,203]);assert.match(f[0].name,/part1/);
    assert.ok(await page.evaluate(()=>+lsGet('vc_ip_export_at',0)>0),'auto-import armed');
  }finally{await page.close2();}
});
(async()=>{let pass=0,fail=0;const only=process.argv[2];for(const t of tests){if(only&&!t.n.includes(only))continue;try{await t.f();pass++;console.log('PASS',t.n);}catch(e){fail++;console.log('FAIL',t.n,'\n   ',e.message.split('\n').slice(0,4).join('\n    '));}}
console.log(`\n${pass} passed, ${fail} failed`);process.exit(fail?1:0);})();
