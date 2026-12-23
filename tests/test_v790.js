// v14.90.0: (1) Sales Export lists credit notes and says on each cancelled/returned bill whether a credit note reverses it.
// (2) Wool / Pashmina HSN 510810 (a YARN heading) replaced by 511211 (woven fabric, Ch.51); products moved once, issued bills unchanged.
const {makeBackend,openApp,waitIdle}=require('./harness');
const assert=require('assert');const path=require('path');
const XLSX_LOCAL=path.join(__dirname,'vendor','xlsx.full.min.js');
const T0='2026-11-01T00:00:00.000Z';
const it=(d,h,p)=>({desc:d,hsn:h,qty:1,unitPrice:p});
function inv(id,no,date,st,g,items,extra){return Object.assign({id,invNo:no,invDate:date,fy:'2026-27',grandTotal:g,shipping:0,discount:0,isGST:true,invoiceStatus:'Active',custName:'Cust '+id,custState:st,isIntra:st==='Punjab',itemsArr:items,updatedAt:T0,invUpdatedAt:T0},extra||{});}
const INVS=[
  inv('A','INV/2026-27/031','2026-11-19','Punjab',1050,[it('Toosh Pashmina','510810',1050)]),
  inv('B','INV/2026-27/032','2026-11-19','Punjab',850,[it('Toosh Pashmina','510810',850)],{invoiceStatus:'Cancelled'}),
  inv('C','INV/2026-27/033','2026-11-20','Haryana',1050,[it('Silk','500720',1050)],{invoiceStatus:'Cancelled'})
];
const CNS=[{id:'C1',cnNo:'CN/2026-27/004',cnDate:'2026-11-19',fy:'2026-27',refInvId:'B',refInvNo:'INV/2026-27/032',custName:'Cust B',custState:'Punjab',reason:'=CMD("x")',creditAmount:850,isGST:true,gstReversed:40.48,taxableReversed:809.52,updatedAt:T0},
  {id:'C2',cnNo:'CN/2026-27/005',cnDate:'2026-10-02',fy:'2026-27',refInvId:'Z',refInvNo:'INV/2026-27/001',custName:'Old',custState:'Punjab',reason:'x',creditAmount:100,isGST:true,gstReversed:4.76,taxableReversed:95.24,updatedAt:T0}];
const PRODS=[{prodNo:11,name:'Toosh Pashmina',hsn:'510810',qty:2,sellPrice:800,cost:500,updatedAt:T0},{prodNo:12,name:'Silk',hsn:'500720',qty:1,sellPrice:900,cost:600,updatedAt:T0}];
const tests=[];const T=(n,f)=>tests.push({n,f});
async function start(vp){
  const be=makeBackend();
  be.sheets.Settings=[{id:'settings',address:'A',phone:'9',gstEnabled:true,gstStartDate:'2026-04-01',updatedAt:'2026-01-01T00:00:00.000Z'}];
  be.sheets.Invoices=INVS.map(x=>Object.assign({},x,{itemsArr:JSON.stringify(x.itemsArr)}));
  be.sheets.CreditNotes=CNS.map(x=>Object.assign({},x));
  be.sheets.Inventory=PRODS.map(x=>Object.assign({},x));
  const page=await openApp(be,{vc_inv:INVS,vc_cn:CNS,vc_stk:PRODS,vc_s:{address:'A',phone:'9',bizName:'T',gstEnabled:true,gstStartDate:'2026-04-01'}});
  await page.route(/cdn\.sheetjs\.com/,r=>r.fulfill({path:XLSX_LOCAL,headers:{'Content-Type':'application/javascript','Access-Control-Allow-Origin':'*'}}));
  if(vp)await page.setViewportSize(vp);
  await page.waitForTimeout(1500);await waitIdle(page,60000);
  return {be,page};
}
const exportNov=page=>page.evaluate(async()=>{await new Promise(r=>vcLoadXlsx(r));let got=null;window.vcSaveXlsx=(wb,name)=>{got={wb,name};};
  _doExport('sales','2026-11-01','2026-11-30','Nov_2026');
  const reg=XLSX.utils.sheet_to_json(got.wb.Sheets['Sales Register'],{header:1});
  const cn=got.wb.Sheets['Credit Notes']?XLSX.utils.sheet_to_json(got.wb.Sheets['Credit Notes'],{header:1}):null;
  let f=null;const ws=got.wb.Sheets['Credit Notes'];if(ws)for(const k in ws){if(ws[k]&&ws[k].v==='=CMD("x")')f=ws[k].t+'|'+(ws[k].f||'');}
  return{names:got.wb.SheetNames,reg,cn,f};});
T('Sales Export: cancelled bill says which credit note reverses it, or that it has none',async()=>{
  const {page}=await start();
  try{
    const r=await exportNov(page);const h=r.reg[0],ni=h.indexOf('Note'),ri=h.indexOf('Bill / Invoice No.');
    assert.ok(ni>0,'Note column');
    const row=no=>r.reg.find(x=>x[ri]===no);
    assert.match(row('INV/2026-27/032')[ni],/Cancelled: reversed by credit note CN\/2026-27\/004/);
    assert.match(row('INV/2026-27/033')[ni],/no credit note/i);
    assert.equal(row('INV/2026-27/031')[ni]||'','');
  }finally{await page.close2();}
});
T('Sales Export: Credit Notes sheet lists the period\'s credit notes with tax split',async()=>{
  const {page}=await start();
  try{
    const r=await exportNov(page);
    assert.deepEqual(r.names,['Sales Register','Credit Notes']);
    assert.equal(r.cn.length,2,'header + one note (October note left out)');
    const h=r.cn[0],x=r.cn[1];
    assert.deepEqual(h,['Credit Note No.','Date','Against Bill','Customer','Reason','Credit Amount (₹)','Taxable Value (₹)','GST Reversed (₹)','CGST (₹)','SGST (₹)','IGST (₹)']);
    assert.deepEqual([x[0],x[2],x[5],x[6],x[7],x[8],x[9],x[10]],['CN/2026-27/004','INV/2026-27/032',850,809.52,40.48,20.24,20.24,0]);
  }finally{await page.close2();}
});
T('Security: a credit-note reason that looks like a formula is plain text',async()=>{
  const {page}=await start();
  try{const r=await exportNov(page);assert.equal(r.f,'s|');}finally{await page.close2();}
});
T('Unit: Wool / Pashmina is 511211 (woven fabric); old 510810 kept readable on old bills',async()=>{
  const {page}=await start();
  try{
    const r=await page.evaluate(()=>({opt:HSN_OPTIONS.map(o=>o.code),g:guessHsnFromName('Toosh Pashmina'),w:guessHsnFromName('wool blend'),old:hsnOptionsHTML('510810').slice(0,80),lbl:hsnLabel('511211')}));
    assert.ok(r.opt.includes('511211'));assert.ok(!r.opt.includes('510810'));
    assert.equal(r.g,'511211');assert.equal(r.w,'511211');
    assert.match(r.old,/510810 — \(custom\)/);assert.match(r.lbl,/Wool \/ Pashmina/);
  }finally{await page.close2();}
});
for(const [label,vp] of [['phone',{width:390,height:844}],['computer',{width:1280,height:800}]]){
  T('Products on 510810 move to 511211 and reach the sheet; issued bills and other products unchanged ('+label+')',async()=>{
    const {page,be}=await start(vp);
    try{
      const r=await page.evaluate(()=>({p11:inventory.find(p=>p.prodNo==11).hsn,p12:inventory.find(p=>p.prodNo==12).hsn,bill:JSON.stringify(invoices.find(i=>i.id==='A').itemsArr)}));
      assert.equal(r.p11,'511211');assert.equal(r.p12,'500720');assert.match(r.bill,/510810/);
      await page.evaluate(()=>syncAll());await waitIdle(page,60000);
      assert.equal(String(be.sheets.Inventory.find(p=>String(p.prodNo)==='11').hsn),'511211');
      assert.equal(String(be.sheets.Inventory.find(p=>String(p.prodNo)==='12').hsn),'500720');
      assert.match(String(be.sheets.Invoices.find(i=>i.id==='A').itemsArr),/510810/);
      assert.deepEqual(page.errors,[]);
    }finally{await page.close2();}
  });
}
(async()=>{
  let pass=0,fail=0;const only=process.argv[2];
  for(const t of tests){if(only&&!t.n.includes(only))continue;const s=Date.now();
    try{await t.f();pass++;console.log('PASS',t.n,'('+(Date.now()-s)+'ms)');}
    catch(e){fail++;console.log('FAIL',t.n,'\n   ',(e&&e.stack||String(e)).split('\n').slice(0,4).join('\n    '));}}
  console.log('\n'+pass+' passed, '+fail+' failed');process.exit(fail?1:0);
})();
