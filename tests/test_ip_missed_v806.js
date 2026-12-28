// v15.8.0: an import names undelivered parcels it did not update and records that did not reach the sheet; Home and Tracking say when some are behind.
const {makeBackend,openApp,waitIdle}=require('./harness');
const assert=require('assert');const path=require('path');
const XLSX_LOCAL=path.join(__dirname,'vendor','xlsx.full.min.js');
const NOW=Date.now(),iso=ms=>new Date(ms).toISOString(),DAY=864e5;
const D=n=>new Date(NOW-n*DAY).toISOString().slice(0,10);
const T0=iso(NOW-3600e3);
const inv=(id,no,date,tracking,extra)=>Object.assign({id,invNo:no,invDate:date,grandTotal:1000,shipping:0,discount:0,invoiceStatus:'Active',custName:'C'+id,custState:'Punjab',
  dispatchMethod:'indiapost',tracking,itemsArr:[{id:1,prodNo:'',desc:'Suit',hsn:'540754',qty:1,unitPrice:1000,discType:'rs',discVal:'',disc:0}],updatedAt:T0,invUpdatedAt:T0},extra||{});
const A='EA111111111IN',B='EA222222222IN',C='EA333333333IN',X='EA444444444IN';
const INVS=()=>[inv('I1','INV-001',D(8),A),inv('I2','INV-002',D(7),B),inv('I3','INV-003',D(6),C),inv('I4','INV-004',D(9),X)];
const TRK=()=>({[A]:{status:'In Transit',updatedAt:iso(NOW-2*DAY)},[B]:{status:'In Transit',updatedAt:iso(NOW-2*DAY)},[C]:{status:'In Transit',updatedAt:iso(NOW-2*DAY)},[X]:{status:'Delivered',updatedAt:iso(NOW-2*DAY)}});
const HDR=['Article Number','Status','Latest Event','Latest Event On','Latest Location'];
const row=(t,s)=>[t,s||'In Transit','Dispatched','20/12/2026 06:30:54','Patiala TMO'];
const tests=[];const T=(n,f)=>tests.push({n,f});
async function start(o={}){
  const sd={vc_inv:o.inv||INVS(),vc_tracking:o.trk||TRK()};
  const be=makeBackend(o.be||{});
  be.sheets.Invoices=sd.vc_inv.map(x=>Object.assign({},x));
  be.sheets.Tracking=Object.entries(sd.vc_tracking).map(([k,v])=>Object.assign({id:k},v));
  const page=await openApp(be,sd);
  await page.route(/cdn\.sheetjs\.com/,r=>r.fulfill({path:XLSX_LOCAL,headers:{'Content-Type':'application/javascript','Access-Control-Allow-Origin':'*'}}));
  if(o.vp)await page.setViewportSize(o.vp);
  await page.waitForTimeout(1500);await waitIdle(page,60000);
  await page.evaluate(()=>showSubPage('tracking'));await page.waitForTimeout(200);
  return{be,page};
}
const imp=(page,rows,name)=>page.evaluate(async([h,rows,name])=>{
  await new Promise(r=>ensureXLSX(r));
  const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([h].concat(rows)),'Sheet1');
  return vcIpImportFile(new File([XLSX.write(wb,{type:'array',bookType:'xlsx'})],name||'r.xlsx'),{auto:false});
},[HDR,rows,name]);
const txt=async(page,sel)=>{const l=page.locator(sel);/* v15.40.0: one line that opens */if(/missed|behind/.test(sel)&&await l.count())await l.first().evaluate(e=>{e.open=true});return(await l.count())&&(await l.first().isVisible())?l.first().innerText():'';};
const uploaded=page=>page.waitForFunction(()=>_trkUploadPending===0,null,{timeout:60000});
const home=async page=>{await page.evaluate(()=>{showPage('dash');renderDashboard();});await page.waitForTimeout(200);return txt(page,'#dash-ip-note');};

for(const [label,vp] of [['phone',{width:390,height:844}],['small phone',{width:320,height:640}],['computer',{width:1280,height:800}]])
T('Import names parcels missing from the file and ones India Post had no details for ('+label+')',async()=>{
  const {page}=await start({vp});
  try{
    await imp(page,[row(A),row(B,'N/A'),row(X,'Delivered')]);await uploaded(page);await page.waitForTimeout(300);
    const t=await txt(page,'#ipt-missed');
    assert.match(t,/2 undelivered parcels were not updated/);
    assert.match(t,/INV-003[^\n]*EA333333333IN[^\n]*not in the file/);
    assert.match(t,/INV-002[^\n]*EA222222222IN[^\n]*India Post had no details/);
    assert.ok(!t.includes(A)&&!t.includes(X),'updated and delivered parcels are not named');
    const b=await page.locator('#ipt-missed').boundingBox();assert.ok(b.x>=0&&b.x+b.width<=vp.width);
    assert.ok(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth),'no sideways scroll');
    assert.match(await home(page),/2 not updated/);
    assert.deepEqual(page.errors,[]);
  }finally{await page.close2();}
});
T('Everything updated: no warning anywhere',async()=>{
  const {page}=await start();
  try{
    await imp(page,[row(A),row(B),row(C)]);await uploaded(page);await page.waitForTimeout(300);
    assert.equal(await txt(page,'#ipt-missed'),'');assert.equal(await txt(page,'#ipt-behind'),'');assert.equal(await txt(page,'.trk-unsent'),'');
    const h=await home(page);assert.match(h,/updated today/);assert.ok(!/not updated/.test(h));
  }finally{await page.close2();}
});
T('Parcels updated by another file minutes ago are not called missed',async()=>{
  const {page}=await start();
  try{
    await imp(page,[row(A),row(B)],'part1.xlsx');await uploaded(page);
    await imp(page,[row(C)],'part2.xlsx');await uploaded(page);await page.waitForTimeout(300);
    assert.equal(await txt(page,'#ipt-missed'),'');
  }finally{await page.close2();}
});
T('Another device sees how many are behind, by name, with no import of its own',async()=>{
  const trk=TRK();trk[X].updatedAt=iso(NOW-60000);trk[C]=undefined;delete trk[C];
  const {page}=await start({trk});
  try{
    const t=await txt(page,'#ipt-behind');
    assert.match(t,/3 undelivered parcels were not in the last update/);for(const n of ['INV-001','INV-002','INV-003'])assert.ok(t.includes(n));
    assert.match(await home(page),/3 not updated/);
  }finally{await page.close2();}
});
T('A parcel billed on the day of the last update, not tracked yet, is not behind',async()=>{
  const trk={[A]:{status:'In Transit',updatedAt:iso(NOW-60000)}};
  const today=new Date(NOW+330*60000).toISOString().slice(0,10);
  const {page}=await start({trk,inv:[inv('I1','INV-001',D(8),A),inv('I2','INV-002',today,B),inv('I3','INV-003',D(6),C,{dispatchDate:today})]});
  try{assert.deepEqual(await page.evaluate(()=>vcIpBehind()),[]);}finally{await page.close2();}
});
T('Never imported: nothing is called behind',async()=>{
  const {page}=await start({trk:{}});
  try{assert.deepEqual(await page.evaluate(()=>vcIpBehind()),[]);}finally{await page.close2();}
});
T('Records the sheet refuses are named, survive a reload, and clear once a sync sends them',async()=>{
  const {page,be}=await start({be:{failIds:new Set([C])}});
  try{
    await imp(page,[row(A),row(B),row(C)]);
    await page.waitForFunction(()=>_trkUploadPending===0,null,{timeout:90000});await page.waitForTimeout(300);
    const t=await txt(page,'.trk-unsent');
    assert.match(t,/1 parcel has not reached the Google Sheet/);assert.match(t,/INV-003/);assert.ok(!t.includes('INV-001'));
    await page.reload();await page.waitForTimeout(1500);await page.evaluate(()=>showSubPage('tracking'));await page.waitForTimeout(200);
    assert.match(await txt(page,'.trk-unsent'),/INV-003/);
    be.opts.failIds=null;
    await waitIdle(page,90000);await page.evaluate(()=>syncAll());await waitIdle(page,90000);await page.waitForTimeout(300);
    assert.equal(await txt(page,'.trk-unsent'),'');
    assert.equal(be.sheets.Tracking.find(x=>x.id===C).lastEvent,'Dispatched');
  }finally{await page.close2();}
});
T('App closed in the middle of saving: named on reopening until sent',async()=>{
  const {page,be}=await start();
  try{
    be.opts.hangWrites=true;
    await imp(page,[row(A)]);await page.waitForTimeout(300);
    assert.equal(await txt(page,'.trk-unsent'),'','while saving, the moving bar shows instead');
    assert.deepEqual(await page.evaluate(()=>Object.keys(lsGet('vc_ip_unsent',{}))),[A]);
    be.opts.hangWrites=false;await page.reload();await page.waitForTimeout(2500);await waitIdle(page,90000);
    assert.equal(be.sheets.Tracking.find(x=>x.id===A).lastEvent,'Dispatched');
    assert.deepEqual(await page.evaluate(()=>Object.keys(lsGet('vc_ip_unsent',{}))),[]);
  }finally{await page.close2();}
});
T('Security: hostile bill number is plain text; broken saved values do no harm',async()=>{
  const evil='<img src=x onerror="window.__xss=1">';
  const {page}=await start({inv:[inv('I1',evil,D(8),A),inv('I2','INV-002',D(7),B)],trk:{[B]:{status:'In Transit',updatedAt:iso(NOW-2*DAY)}}});
  try{
    await imp(page,[row(B)]);await uploaded(page);await page.waitForTimeout(300);
    assert.ok((await txt(page,'#ipt-missed')).includes('<img src=x'));
    for(const bad of ['x',5,[],{a:1,[A]:{}},null])await page.evaluate(b=>{lsSet('vc_ip_unsent',b);lsSet('vc_ip_last_import',{at:new Date().toISOString(),missed:b});showSubPage('tracking');vcIpDashNote();},bad);
    assert.equal(await page.evaluate(()=>window.__xss),undefined);assert.deepEqual(page.errors,[]);
  }finally{await page.close2();}
});
(async()=>{let pass=0,fail=0;const only=process.argv[2];for(const t of tests){if(only&&!t.n.includes(only))continue;try{await t.f();pass++;console.log('PASS',t.n);}catch(e){fail++;console.log('FAIL',t.n,'\n   ',e.message.split('\n').slice(0,4).join('\n    '));}}
console.log(`\n${pass} passed, ${fail} failed`);process.exit(fail?1:0);})();
