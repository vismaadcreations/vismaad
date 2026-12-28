// v14.88.0: India Post: time on "Last updated", card refreshes after an import, green "Imported at" box, moving bar while saving.
const {makeBackend,openApp,waitIdle}=require('./harness');
const assert=require('assert');const path=require('path');
const XLSX_LOCAL=path.join(__dirname,'vendor','xlsx.full.min.js');
const NOW=Date.now(),iso=ms=>new Date(ms).toISOString();
const D=n=>new Date(NOW-n*864e5).toISOString().slice(0,10);
const T0=iso(NOW-3600e3);
function inv(id,no,date,tracking,extra){return Object.assign({id,invNo:no,invDate:date,grandTotal:1000,shipping:0,discount:0,invoiceStatus:'Active',custName:'C'+id,custState:'Punjab',
  dispatchMethod:'indiapost',tracking,itemsArr:[{id:1,prodNo:'',desc:'Suit',hsn:'540754',qty:1,unitPrice:1000,discType:'rs',discVal:'',disc:0}],updatedAt:T0,invUpdatedAt:T0},extra||{});}
const INVS=[inv('I1','INV-001',D(1),'EA111111111IN'),inv('I2','INV-002',D(2),'EA222222222IN'),inv('I6','INV-006',D(6),'EA666666666IN')];
const HDR=['Article Number','Article Type','Booked At','Booked On','Destination','Status','Last Event'];
const tests=[];const T=(n,f)=>tests.push({n,f});
async function start(td,vp,beOpts){
  const sd={vc_inv:INVS,vc_tracking:td||{EA111111111IN:{status:'In Transit',updatedAt:iso(NOW-3*864e5)}}};
  const be=makeBackend(beOpts||{});
  be.sheets.Invoices=sd.vc_inv.map(x=>Object.assign({},x));
  be.sheets.Tracking=Object.entries(sd.vc_tracking).map(([k,v])=>Object.assign({id:k},v));
  const page=await openApp(be,sd);
  await page.route(/cdn\.sheetjs\.com/,r=>r.fulfill({path:XLSX_LOCAL,headers:{'Content-Type':'application/javascript','Access-Control-Allow-Origin':'*'}}));
  if(vp)await page.setViewportSize(vp);
  await page.waitForTimeout(1500);await waitIdle(page,60000);
  return {be,page};
}
async function importRows(page,rows,name,auto){
  return page.evaluate(async([h,rows,name,auto])=>{
    await new Promise(r=>ensureXLSX(r));
    const ws=XLSX.utils.aoa_to_sheet([h].concat(rows));const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,'Sheet1');
    return vcIpImportFile(new File([XLSX.write(wb,{type:'array',bookType:'xlsx'})],name),{auto});
  },[HDR,rows,name,auto]);
}
// ── unit ──
T('Unit: when-text shows today/yesterday with time, older as days ago',async()=>{
  const {page}=await start();
  try{
    const r=await page.evaluate(()=>{const d=new Date();d.setHours(16,5,0,0);const y=new Date(d);y.setDate(y.getDate()-1);y.setHours(9,30,0,0);
      const old=new Date(d);old.setDate(old.getDate()-4);const mid=new Date(d);mid.setHours(0,7,0,0);const noon=new Date(d);noon.setHours(12,0,0,0);
      return[_vcIpWhenText(d.toISOString()),_vcIpWhenText(y.toISOString()),_vcIpWhenText(old.toISOString()),_vcIpWhenText(''),_vcIpWhenText(mid.toISOString()),_vcIpWhenText(noon.toISOString()),_vcIpTime(d.toISOString())];});
    assert.deepEqual(r,['today, 4:05 pm','yesterday, 9:30 am','4 days ago','never','today, 12:07 am','today, 12:00 pm','4:05 pm']);
  }finally{await page.close2();}
});
// ── integration ──
for(const [label,vp] of [['phone',{width:390,height:844}],['computer',{width:1280,height:800}]]){
  T('After an import ('+label+'): card refreshes at once with the time, and a green Imported box with counts',async()=>{
    const {page}=await start(null,vp);
    try{
      await page.evaluate(()=>{lsSet('vc_ip_export_at',Date.now()-60000);showSubPage('tracking');});await page.waitForTimeout(300);
      assert.match(await page.locator('#ipt-card').innerText(),/Last updated 3 days ago/);
      await importRows(page,[['EA111111111IN','','','','','Delivered',''],['EA666666666IN','','','','','In Transit','']],'bulk-articles.xlsx',true);
      await page.waitForTimeout(500);
      const t=await page.locator('#ipt-card').innerText();
      assert.match(t,/Last updated today, \d{1,2}:\d{2} (am|pm)/,'time shown without reopening the page');
      assert.match(t,/Update India Post tracking \(2\)/);
      const box=page.locator('#ipt-done');assert.ok(await box.isVisible());
      const bt=await box.innerText();
      assert.match(bt,/Imported at \d{1,2}:\d{2} (am|pm) from bulk-articles\.xlsx/);assert.match(bt,/2 records/);assert.match(bt,/1 newly delivered/);
      const bb=await box.boundingBox();assert.ok(bb.x>=0&&bb.x+bb.width<=vp.width);
      // Home line has the time too
      await page.evaluate(()=>{showPage('dash');renderDashboard();});await page.waitForTimeout(300);
      assert.match(await page.locator('#dash-ip-note').innerText(),/India Post updated today, \d{1,2}:\d{2} (am|pm) · 2 parcels not delivered/);
      // next Update hides the box
      await page.evaluate(()=>{window.open=()=>({});window.vcSaveXlsx=()=>{};showSubPage('tracking');});await page.waitForTimeout(300);
      await page.click('#ipt-update-btn');await page.waitForTimeout(1500);
      assert.equal(await page.locator('#ipt-done').isVisible().catch(()=>false),false,'box gone after next Update');
      assert.deepEqual(page.errors,[]);
    }finally{await page.close2();}
  });
}
T('File name in the green box is shown as plain text',async()=>{
  const {page}=await start(null,{width:1280,height:800});
  try{
    await page.evaluate(()=>showSubPage('tracking'));await page.waitForTimeout(300);
    await importRows(page,[['EA666666666IN','','','','','In Transit','']],'<img src=x onerror="window.__xss=1">.xlsx',false);
    await page.waitForTimeout(500);
    assert.equal(await page.evaluate(()=>window.__xss),undefined);
    assert.match(await page.locator('#ipt-done').innerText(),/<img src=x/);
  }finally{await page.close2();}
});
T('Moving bar shows while results are saving to the sheet, and goes when done',async()=>{
  const {page,be}=await start(null,{width:1280,height:800},{delayMs:2500});
  try{
    await page.evaluate(()=>showSubPage('tracking'));await page.waitForTimeout(300);
    await importRows(page,[['EA666666666IN','','','','','In Transit','']],'r.xlsx',false);
    await page.waitForTimeout(400);
    const during=await page.evaluate(()=>{const n=document.querySelector('#ipt-card .trk-upload-note');return{vis:n&&n.style.display!=='none',bar:!!(n&&n.querySelector('.vc-ip-bar')),t:n&&n.textContent};});
    assert.ok(during.vis&&during.bar,'bar visible while saving: '+JSON.stringify(during));
    await page.waitForFunction(()=>{const n=document.querySelector('#ipt-card .trk-upload-note');return n&&n.style.display==='none';},null,{timeout:20000});
  }finally{await page.close2();}
});
(async()=>{let pass=0,fail=0;const only=process.argv[2];for(const t of tests){if(only&&!t.n.includes(only))continue;try{await t.f();pass++;console.log('PASS',t.n);}catch(e){fail++;console.log('FAIL',t.n,'\n   ',e.message.split('\n').slice(0,3).join('\n    '));}}
console.log(`\n${pass} passed, ${fail} failed`);process.exit(fail?1:0);})();
