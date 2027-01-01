// v14.89.0: Monthly GST pack — last month's bills (one PDF, Triplicate) + GST Excel for the CA, Home card from the 1st,
// one-tap send (share sheet on phone, download + WhatsApp chat on computer), "Stock count N" shown as Unstitched Suit.
const {makeBackend,openApp,waitIdle}=require('./harness');
const assert=require('assert');const path=require('path');
const XLSX_LOCAL=path.join(__dirname,'vendor','xlsx.full.min.js');
const T0='2026-11-01T00:00:00.000Z';
// a GSTIN with a valid check digit (same algorithm as sbGstinValid)
function gstin(base14){const cs='0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ';let t=0;for(let i=0;i<14;i++){const v=cs.indexOf(base14[i])*(i%2?2:1);t+=Math.floor(v/36)+v%36;}return base14+cs[(36-t%36)%36];}
const GSTIN_HR=gstin('06AABCU9603R1Z');
function it(desc,hsn,qty,price,extra){return Object.assign({id:Math.random(),prodNo:'',desc,hsn,qty,unitPrice:price,discType:'rs',discVal:'',disc:0},extra||{});}
function inv(id,no,date,state,grand,ship,items,extra){return Object.assign({id,invNo:no,invDate:date,fy:'2026-27',grandTotal:grand,shipping:ship,discount:0,invoiceStatus:'Active',isGST:true,
  custName:'Cust '+id,custPhone:'98765'+String(id).replace(/\D/g,'').padStart(5,'0'),custAddress:'Secret street 1',custState:state,isIntra:state==='Punjab',costPrice:500,shippingCost:40,
  dispatchMethod:'walkin',itemsArr:items,updatedAt:T0,invUpdatedAt:T0},extra||{});}
const INVS=[
  inv('O1','INV/2026-27/010','2026-10-30','Punjab',1050,0,[it('Silk A','500720',1,1050)]),
  inv('N1','INV/2026-27/011','2026-11-02','Punjab',1050,0,[it('Silk B','500720',1,1050)]),
  inv('N2','INV/2026-27/012','2026-11-05','Uttarakhand',1100,50,[it('Stock count 97','540754',1,1050)],{dispatchMethod:'indiapost'}),
  inv('N3','INV/2026-27/014','2026-11-07','Punjab',2100,0,[it('Crepe','540754',2,1050)],{invoiceStatus:'Cancelled'}),
  inv('N4','INV/2026-27/015','2026-11-10','Haryana',2100,0,[it('Silk C','500720',1,1050),it('Georgette','540754',1,1050)],{custGstin:GSTIN_HR}),
  inv('N5','INV/2026-27/016','2026-11-12','Maharashtra',120000,0,[it('Bridal','',1,120000)]),
  inv('N6','INV/2026-27/017','2026-11-20','Punjab',1050,0,[it('Silk D','500720',1,1050)],{invoiceStatus:'Returned'}),
  inv('B1','BOS-001','2026-11-21','Punjab',500,0,[it('Old stock','540754',1,500)],{isGST:false}),
  inv('D1','INV/2026-27/018','2026-12-01','Punjab',1050,0,[it('Silk E','500720',1,1050)])
];
const CNS=[
  {id:'C1',cnNo:'CN/2026-27/001',cnDate:'2026-11-22',fy:'2026-27',refInvId:'N6',refInvNo:'INV/2026-27/017',custName:'Cust N6',custState:'Punjab',reason:'Return',creditAmount:1050,isGST:true,gstReversed:50,taxableReversed:1000,updatedAt:T0},
  {id:'C2',cnNo:'CN/2026-27/002',cnDate:'2026-11-03',fy:'2026-27',refInvId:'O1',refInvNo:'INV/2026-27/010',custName:'Cust O1',custState:'Punjab',reason:'Price',creditAmount:525,isGST:true,gstReversed:25,taxableReversed:500,updatedAt:T0}
];
const tests=[];const T=(n,f)=>tests.push({n,f});
T('v15.83.0: a bill number with 17 or more digits does not freeze the pack; other numbers are still checked',async()=>{
  const {page}=await start(null,{});
  try{const r=await Promise.race([page.evaluate(()=>{const b=invoices.find(i=>i.id==='N2'),l=[...invoices,...['1797140074492000531','9007199254740991'].map((n,i)=>({...b,id:'X'+i,invNo:'VC/'+n}))];const p=gpBuild({invoices:l,creditNotes:[],debitNotes:[]},'2026-11');return{n:p.bills.length,t:p.checks.map(c=>c.text).join(' | ')};}),new Promise((_,no)=>setTimeout(()=>no(new Error('frozen')),8000))]);
    assert.equal(r.n,8);assert.match(r.t,/Missing bill number: INV\/2026-27\/013/);assert.doesNotMatch(r.t,/Missing[^|]*VC\//);}finally{await page.close2();}
});
async function start(vp,opt){
  opt=opt||{};
  const invs=opt.invs||INVS;
  const be=makeBackend();
  be.sheets.Settings=[{id:'settings',address:'Addr 1',phone:'9999999999',gstin:'03ABCDE1234F1Z5',gstEnabled:true,gstStartDate:'2026-04-01',legalName:'Test Legal',updatedAt:'2026-01-01T00:00:00.000Z'}];
  be.sheets.Invoices=invs.map(x=>Object.assign({},x,{itemsArr:JSON.stringify(x.itemsArr)}));
  be.sheets.CreditNotes=CNS.map(x=>Object.assign({},x));
  if(opt.popup)be.sheets.PopupState=opt.popup;
  const seed={vc_inv:invs,vc_cn:CNS,vc_s:Object.assign({address:'Addr 1',phone:'9999999999',bizName:'Test Biz',gstEnabled:true,gstStartDate:'2026-04-01',gstin:'03ABCDE1234F1Z5'},opt.s||{})};
  const page=await openApp(be,seed);
  await page.route(/cdn\.sheetjs\.com/,r=>r.fulfill({path:XLSX_LOCAL,headers:{'Content-Type':'application/javascript','Access-Control-Allow-Origin':'*'}}));
  if(vp)await page.setViewportSize(vp);
  await page.clock.setFixedTime(new Date(opt.now||'2026-12-01T10:00:00+05:30'));
  await page.waitForTimeout(1500);await waitIdle(page,60000);
  return {be,page};
}
const pack=page=>page.evaluate(()=>{const p=gpBuild({invoices,creditNotes,debitNotes},'2026-11');return JSON.parse(JSON.stringify(p));});
const r2=n=>Math.round(n*100)/100;

// ── unit ──
T('Unit: months, labels, due dates, file names, description clean-up',async()=>{
  const {page}=await start();
  try{
    const r=await page.evaluate(()=>[gpPrevMonth('2026-12-01'),gpPrevMonth('2027-01-15'),gpMonthLabel('2026-11'),gpDue('2026-11'),gpDue('2026-12'),gpFileNames('2026-11'),
      gpCleanDesc('Stock count 97'),gpCleanDesc('stock count #12 (Blue)'),gpCleanDesc('Stock Count'),gpCleanDesc('Silk Stock count'),gpCleanDesc('Kanjivaram Silk'),vcBillDesc('Stock count 5'),vcBillDesc('Toosh Pashmina')]);
    assert.deepEqual(r,['2026-11','2026-12','November 2026',{r1:'2026-12-11',r3b:'2026-12-20'},{r1:'2027-01-11',r3b:'2027-01-20'},
      {pdf:'Vismaad_Bills_Nov_2026.pdf',xlsx:'Vismaad_GST_Nov_2026.xlsx'},
      'Unstitched Suit','Unstitched Suit (Blue)','Unstitched Suit','Silk Stock count','Kanjivaram Silk','Unstitched Suit','Toosh Pashmina']);
  }finally{await page.close2();}
});
T('Unit: bills in the pack = Tax Invoices dated in the month, by number; others left out',async()=>{
  const {page}=await start();
  try{
    const p=await pack(page);
    assert.deepEqual(p.bills.map(b=>b.invNo),['INV/2026-27/011','INV/2026-27/012','INV/2026-27/014','INV/2026-27/015','INV/2026-27/016','INV/2026-27/017']);
    assert.equal(p.bosCount,1);
  }finally{await page.close2();}
});
T('Unit: totals net of credit notes; cancelled bill with no credit note counts zero',async()=>{
  const {page}=await start();
  try{
    const t=(await pack(page)).totals;
    assert.equal(t.taxable,117828.08);assert.equal(t.gst,5896.92);
    assert.equal(t.cgst,12.5);assert.equal(t.sgst,12.5);assert.equal(t.igst,5871.92);
    assert.equal(r2(t.cgst+t.sgst+t.igst),t.gst);
  }finally{await page.close2();}
});
T('Unit: register rows: cancelled zero, returned-with-credit-note full, B2B/B2C, clean description, no private columns',async()=>{
  const {page}=await start();
  try{
    const p=await pack(page);const by=n=>p.rows.find(r=>r.invNo===n);
    const n3=by('INV/2026-27/014');assert.equal(n3.status,'Cancelled');assert.equal(n3.taxable,0);assert.equal(n3.gst,0);assert.equal(n3.value,0);assert.match(n3.note,/cancelled/i);
    const n6=by('INV/2026-27/017');assert.equal(n6.taxable,1000);assert.match(n6.note,/CN\/2026-27\/001/);
    assert.equal(by('INV/2026-27/015').type,'B2B');assert.equal(by('INV/2026-27/015').gstin,GSTIN_HR);
    assert.equal(by('INV/2026-27/011').type,'B2C');
    const n2=by('INV/2026-27/012');assert.match(n2.items,/^Unstitched Suit/);assert.equal(n2.igst,57.63);assert.equal(n2.shipTaxable,42.37);
    assert.equal(n2.pos,'Uttarakhand (05)');
    const n1=by('INV/2026-27/011');assert.equal(n1.cgst,25);assert.equal(n1.sgst,25);assert.equal(n1.igst,0);
    const keys=Object.keys(n1).join(' ');assert.doesNotMatch(keys,/phone|address|cost|profit|itc/i);
  }finally{await page.close2();}
});
T('Unit: HSN summary split B2B / B2C, credit notes reduce their bill\'s HSN, shipping 9965, UQC PCS',async()=>{
  const {page}=await start();
  try{
    const h=(await pack(page)).hsn;const f=(type,hsn)=>h.find(x=>x.type===type&&x.hsn===hsn);
    const s=f('B2C','500720');assert.equal(s.taxable,500);assert.equal(s.cgst,12.5);assert.equal(s.sgst,12.5); // 1000 (011) + 1000 (017) − 1000 (CN 001) − 500 (CN 002)assert.equal(s.igst,0);assert.equal(s.qty,2);assert.equal(s.uqc,'PCS');assert.equal(s.rate,5);
    assert.match(s.desc,/Unstitched suit fabric/i);assert.match(s.desc,/silk/i);
    const g=f('B2C','540754');assert.equal(g.taxable,1000);assert.equal(g.igst,50);assert.equal(g.qty,1);
    const sh=f('B2C','9965');assert.equal(sh.taxable,42.37);assert.equal(sh.igst,7.63);assert.equal(sh.rate,18);assert.equal(sh.uqc,'NA');
    assert.equal(f('B2B','500720').taxable,1000);assert.equal(f('B2B','500720').igst,50);assert.equal(f('B2B','540754').taxable,1000);
    const miss=h.find(x=>x.type==='B2C'&&x.hsn==='');assert.ok(miss,'missing-HSN row kept so totals match');assert.equal(miss.taxable,114285.71);
    // HSN totals add up to the return totals
    const sum=k=>r2(h.reduce((a,x)=>a+x[k],0));const t=(await pack(page)).totals;
    assert.equal(sum('taxable'),t.taxable);assert.equal(sum('igst'),t.igst);assert.equal(sum('cgst'),t.cgst);
  }finally{await page.close2();}
});
T('Unit: documents issued (Table 13), inter-state to unregistered by state (3B 3.2)',async()=>{
  const {page}=await start();
  try{
    const p=await pack(page);
    const inv=p.docs.find(d=>/Invoices/.test(d.nature));
    assert.deepEqual([inv.from,inv.to,inv.total,inv.cancelled,inv.net],['INV/2026-27/011','INV/2026-27/017',6,1,5]);
    const cn=p.docs.find(d=>/Credit/.test(d.nature));assert.deepEqual([cn.from,cn.to,cn.total,cn.cancelled,cn.net],['CN/2026-27/001','CN/2026-27/002',2,0,2]);
    assert.ok(!p.docs.find(d=>/Debit/.test(d.nature)),'no debit-note row when none issued');
    assert.deepEqual(p.interB2C.map(x=>[x.state,x.taxable,x.igst]),[['Maharashtra (27)',114285.71,5714.29],['Uttarakhand (05)',1042.37,57.63]]);
  }finally{await page.close2();}
});
T('Unit: checks find the gap, cancelled, returned, missing HSN, Stock count, over ₹1 lakh inter-state, Bill of Supply',async()=>{
  const {page}=await start();
  try{
    const c=(await pack(page)).checks.map(x=>x.level+': '+x.text).join('\n');
    assert.match(c,/warn: .*INV\/2026-27\/013/);
    assert.match(c,/INV\/2026-27\/014.*cancelled/i);
    assert.match(c,/warn: .*INV\/2026-27\/016.*HSN/i);
    assert.match(c,/warn: .*INV\/2026-27\/016.*1 lakh/i);
    assert.match(c,/INV\/2026-27\/012.*Stock count/i);
    assert.match(c,/1 Bill of Supply/i);
    assert.doesNotMatch(c,/INV\/2026-27\/017.*no credit note/i,'returned bill has its credit note');
  }finally{await page.close2();}
});
T('Unit: empty month = nil return note; CA message text',async()=>{
  const {page}=await start();
  try{
    const r=await page.evaluate(()=>{const p=gpBuild({invoices,creditNotes,debitNotes},'2026-08');return{n:p.bills.length,c:p.checks.map(x=>x.text).join(' '),m:gpCaText(gpBuild({invoices,creditNotes,debitNotes},'2026-11'))};});
    assert.equal(r.n,0);assert.match(r.c,/nil/i);
    assert.match(r.m,/GST for November 2026/);assert.match(r.m,/6 Tax Invoices \(INV\/2026-27\/011 to INV\/2026-27\/017\), 1 cancelled/);
    assert.match(r.m,/Taxable value: ₹1,17,828\.08/);assert.match(r.m,/Total GST: ₹5,896\.92/);assert.match(r.m,/Credit notes: 2/);
    assert.match(r.m,/Vismaad_Bills_Nov_2026\.pdf/);assert.match(r.m,/Vismaad_GST_Nov_2026\.xlsx/);
  }finally{await page.close2();}
});
T('Unit: Excel workbook has the six sheets; Sales Register has no phone, address, cost or profit; totals row',async()=>{
  const {page}=await start();
  try{
    const r=await page.evaluate(async()=>{await new Promise(r=>vcLoadXlsx(r));const wb=gpWorkbook(gpBuild({invoices,creditNotes,debitNotes},'2026-11'));
      const reg=XLSX.utils.sheet_to_json(wb.Sheets['Sales Register'],{header:1});
      return{names:wb.SheetNames,hdr:reg[0],last:reg[reg.length-1],n:reg.length,sum:XLSX.utils.sheet_to_json(wb.Sheets['Summary'],{header:1}).map(r=>r.join('|')).join('\n'),
        hsn:XLSX.utils.sheet_to_json(wb.Sheets['HSN Summary'],{header:1})[0]};});
    assert.deepEqual(r.names,['Summary','Sales Register','HSN Summary','Documents Issued','Credit-Debit Notes','Checks']);
    assert.doesNotMatch(r.hdr.join(' '),/phone|address|whatsapp|cost|profit|itc|tracking/i);
    for(const h of ['Bill No.','Date','Customer Name','Customer GSTIN','Place of Supply','B2B / B2C','HSN','Taxable Value (₹)','CGST (₹)','SGST (₹)','IGST (₹)','Invoice Value (₹)','Status'])assert.ok(r.hdr.includes(h),'header '+h);
    assert.equal(r.last[0],'TOTAL');assert.equal(r.n,1+6+1);
    assert.match(r.sum,/3\.1\(a\)/);assert.match(r.sum,/117828\.08/);assert.match(r.sum,/GSTR-1 due/);
    assert.deepEqual(r.hsn.slice(0,4),['B2B / B2C','HSN','Description','UQC']);
  }finally{await page.close2();}
});

// ── integration ──
for(const [label,vp] of [['phone',{width:390,height:844}],['computer',{width:1280,height:800}]]){
  T('Home card on the 1st ('+label+'): shows last month, opens the pack, fits the screen',async()=>{
    const {page}=await start(vp);
    try{
      await page.evaluate(()=>{showPage('dash');renderDashboard();});await page.waitForTimeout(300);
      const card=page.locator('#dash-gst');assert.ok(await card.isVisible());
      const t=await card.innerText();assert.match(t,/November 2026 GST pack ready/);assert.match(t,/GSTR-1 by 11 Dec/);assert.match(t,/GSTR-3B by 20 Dec/);
      const bb=await card.boundingBox();assert.ok(bb.x>=0&&bb.x+bb.width<=vp.width+1);
      await page.click('#dash-gst-open');await page.waitForTimeout(300);
      const m=page.locator('#gp-modal .modal');assert.ok(await m.isVisible());
      const mt=await m.innerText();assert.match(mt,/6 Tax Invoices/);assert.match(mt,/1 cancelled/);assert.match(mt,/INV\/2026-27\/013/);
      const mb=await m.boundingBox();assert.ok(mb.x>=0&&mb.x+mb.width<=vp.width+1,'modal fits');
      assert.deepEqual(page.errors,[]);
    }finally{await page.close2();}
  });
}
T('Phone: Make files then Send files shares the PDF and the Excel together; Message CA opens his chat with the summary',async()=>{
  const {page}=await start({width:390,height:844});
  try{
    await page.evaluate(()=>{window.__opened=[];window.open=u=>{window.__opened.push(u);return{};};
      navigator.canShare=()=>true;navigator.share=async d=>{window.__shared=d.files.map(f=>f.name+':'+f.type+':'+(f.size>500));};
      vcGpOpen('2026-11');});
    await page.fill('#gp-ca','+91 90000 00044');
    await page.click('#gp-make');await page.waitForFunction(()=>document.getElementById('gp-send')&&!document.getElementById('gp-send').disabled,null,{timeout:90000});
    await page.click('#gp-send');await page.waitForTimeout(500);
    const sh=await page.evaluate(()=>window.__shared);
    assert.deepEqual(sh,['Vismaad_Bills_Nov_2026.pdf:application/pdf:true','Vismaad_GST_Nov_2026.xlsx:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet:true']);
    await page.click('#gp-msg');await page.waitForTimeout(300);
    const u=await page.evaluate(()=>window.__opened[0]);
    assert.match(u,/^https:\/\/wa\.me\/919000000044\?text=/);assert.match(decodeURIComponent(u),/GST for November 2026/);
    assert.equal(await page.evaluate(()=>JSON.parse(localStorage.getItem('vc_s')).caWa),'919000000044','number kept on this device');
    assert.deepEqual(page.errors,[]);
  }finally{await page.close2();}
});
T('PDF holds every bill of the month as the Triplicate copy, one page each',async()=>{
  const {page}=await start({width:1280,height:800});
  try{
    const r=await page.evaluate(()=>{const p=gpBuild({invoices,creditNotes,debitNotes},'2026-11');const h=gpPdfHtml(p);
      const d=document.createElement('div');d.innerHTML=h;return{pages:d.querySelectorAll('.print-page').length,trip:(h.match(/TRIPLICATE FOR SUPPLIER/g)||[]).length,orig:(h.match(/ORIGINAL FOR RECIPIENT/g)||[]).length};});
    assert.deepEqual(r,{pages:6,trip:6,orig:0});
  }finally{await page.close2();}
});
T('Computer: Send files downloads both files and opens the CA chat',async()=>{
  const {page}=await start({width:1280,height:800},{s:{caWa:'919000000044'}});
  try{
    await page.evaluate(()=>{window.__opened=[];window.open=u=>{window.__opened.push(u);return{};};navigator.canShare=undefined;vcGpOpen('2026-11');});
    assert.equal(await page.inputValue('#gp-ca'),'+91 90000 00044');
    await page.click('#gp-make');await page.waitForFunction(()=>document.getElementById('gp-send')&&!document.getElementById('gp-send').disabled,null,{timeout:90000});
    const names=[];page.on('download',d=>names.push(d.suggestedFilename()));
    await page.click('#gp-send');await page.waitForTimeout(1500);
    assert.deepEqual(names.sort(),['Vismaad_Bills_Nov_2026.pdf','Vismaad_GST_Nov_2026.xlsx']);
    assert.match(await page.evaluate(()=>window.__opened[0]||''),/^https:\/\/wa\.me\/919000000044\?text=/);
  }finally{await page.close2();}
});
T('Mark as sent hides the card and syncs to the sheet; another device that reads it hides the card too',async()=>{
  const {page,be}=await start({width:390,height:844});
  try{
    await page.evaluate(()=>vcGpOpen('2026-11'));
    await page.click('#gp-done');await page.waitForTimeout(300);
    await page.evaluate(()=>{showPage('dash');renderDashboard();});
    assert.equal(await page.locator('#dash-gst').isVisible(),false);
    await page.evaluate(()=>syncAll());await waitIdle(page,60000);
    const ps=(be.sheets.PopupState||[]).map(r=>r.reviewSkipped).join('');
    assert.match(ps,/gstpack:2026-11/);
    // second device
    const {page:p2}=await start({width:390,height:844},{popup:be.sheets.PopupState});
    try{await p2.evaluate(()=>{showPage('dash');renderDashboard();});await p2.waitForTimeout(300);
      assert.equal(await p2.locator('#dash-gst').isVisible(),false);}finally{await p2.close2();}
  }finally{await page.close2();}
});
T('Card hidden when GST mode is off; card for December shows on 1 January',async()=>{
  const {page}=await start({width:390,height:844},{now:'2027-01-01T09:00:00+05:30'});
  try{
    await page.evaluate(()=>{showPage('dash');renderDashboard();});await page.waitForTimeout(200);
    assert.match(await page.locator('#dash-gst').innerText(),/December 2026 GST pack ready/);
    await page.evaluate(()=>{S.gstEnabled=false;renderDashboard();});await page.waitForTimeout(200);
    assert.equal(await page.locator('#dash-gst').isVisible(),false);
  }finally{await page.close2();}
});
T('Reports page has a Monthly GST pack button with a month choice',async()=>{
  const {page}=await start({width:390,height:844});
  try{
    const h=await page.evaluate(()=>buildExportPage());
    assert.match(h,/Monthly GST pack/);assert.match(h,/id="gp-month"/);
  }finally{await page.close2();}
});
T('New bills: a product named "Stock count 97" goes on the bill as Unstitched Suit',async()=>{
  const {page}=await start({width:390,height:844});
  try{
    const d=await page.evaluate(()=>{inventory.push({prodNo:97,name:'Stock count 97',qty:2,sellPrice:800,cost:500,hsn:'540754'});
      items.length=0;items.push({id:9001,prodNo:'',desc:'Unstitched Suit',hsn:'540754',qty:1,unitPrice:0,discType:'rs',discVal:''});
      lookupProduct(9001,'97',true);return items[0].desc+'|'+items[0].prodNo;});
    assert.equal(d,'Unstitched Suit|97');
  }finally{await page.close2();}
});

// ── security ──
T('Security: customer names and bill numbers are shown as text in the card, modal and checks',async()=>{
  const bad=INVS.map(x=>Object.assign({},x));bad[1]=Object.assign({},bad[1],{custName:'<img src=x onerror="window.__xss=1">',invNo:'INV/2026-27/011<script>window.__xss=2</script>'});
  const {page}=await start({width:390,height:844},{invs:bad});
  try{
    await page.evaluate(()=>{showPage('dash');renderDashboard();vcGpOpen('2026-11');});await page.waitForTimeout(400);
    assert.equal(await page.evaluate(()=>window.__xss),undefined);
    assert.equal(await page.locator('#gp-modal img').count(),0);
  }finally{await page.close2();}
});
T('Security: CA number must be a real phone number; link carries digits only',async()=>{
  const {page}=await start({width:390,height:844});
  try{
    await page.evaluate(()=>{window.__opened=[];window.open=u=>{window.__opened.push(u);return{};};vcGpOpen('2026-11');});
    await page.fill('#gp-ca','javascript:alert(1)');await page.click('#gp-msg');await page.waitForTimeout(200);
    assert.equal(await page.evaluate(()=>window.__opened.length),0);
    assert.notEqual(await page.evaluate(()=>JSON.parse(localStorage.getItem('vc_s')).caWa||''),'javascript:alert(1)');
    await page.fill('#gp-ca','90000 00044/../evil?x=');await page.click('#gp-msg');await page.waitForTimeout(200);
    const u=await page.evaluate(()=>window.__opened[0]||'');
    assert.match(u,/^https:\/\/wa\.me\/919000000044\?text=[^/]*$/);
  }finally{await page.close2();}
});
T('Security: a name that looks like a spreadsheet formula is stored as plain text in the Excel; CA number never goes to the Settings sheet',async()=>{
  const bad=INVS.map(x=>Object.assign({},x));bad[1]=Object.assign({},bad[1],{custName:'=HYPERLINK("http://evil","x")'});
  const {page,be}=await start({width:390,height:844},{invs:bad,s:{caWa:'919000000044'}});
  try{
    const c=await page.evaluate(async()=>{await new Promise(r=>vcLoadXlsx(r));const wb=gpWorkbook(gpBuild({invoices,creditNotes,debitNotes},'2026-11'));
      const ws=wb.Sheets['Sales Register'];const out=[];for(const k in ws){if(ws[k]&&ws[k].v==='=HYPERLINK("http://evil","x")')out.push(ws[k].t+'|'+(ws[k].f||''));}return out;});
    assert.deepEqual(c,['s|']);
    await page.evaluate(()=>{S.updatedAt=new Date().toISOString();return syncAll();});await waitIdle(page,60000);
    assert.doesNotMatch(JSON.stringify(be.sheets.Settings||[]),/9000000044/);
    assert.match(await page.evaluate(()=>JSON.stringify(settingsForSheet())),/^(?!.*caWa)/);
  }finally{await page.close2();}
});

(async()=>{
  let pass=0,fail=0;const only=process.argv[2];
  for(const t of tests){
    if(only&&!t.n.includes(only))continue;
    const s=Date.now();
    try{await t.f();pass++;console.log('PASS',t.n,'('+(Date.now()-s)+'ms)');}
    catch(e){fail++;console.log('FAIL',t.n,'\n   ',(e&&e.stack||String(e)).split('\n').slice(0,4).join('\n    '));}
  }
  console.log('\n'+pass+' passed, '+fail+' failed');process.exit(fail?1:0);
})();
