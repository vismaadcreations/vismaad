// v14.85.0: India Post tracking shortcut: undelivered-only file, one-tap Update, auto-import from Downloads, Home reminder.
const {makeBackend,openApp,waitIdle}=require('./harness');
const assert=require('assert');
const path=require('path');
const XLSX_LOCAL=path.join(__dirname,'vendor','xlsx.full.min.js');
const NOW=Date.now(),iso=ms=>new Date(ms).toISOString();
const D=n=>new Date(NOW-n*864e5).toISOString().slice(0,10);
const T0=iso(NOW-3600e3);
function inv(id,no,date,tracking,extra){return Object.assign({id,invNo:no,invDate:date,grandTotal:1000,shipping:0,discount:0,invoiceStatus:'Active',custName:'C'+id,custState:'Punjab',
  dispatchMethod:'indiapost',tracking,itemsArr:[{id:1,prodNo:'',desc:'Suit',hsn:'540754',qty:1,unitPrice:1000,discType:'rs',discVal:'',disc:0}],updatedAt:T0,invUpdatedAt:T0},extra||{});}
const INVS=[
  inv('I1','INV-001',D(1),'EA111111111IN'),                       // in transit
  inv('I2','INV-002',D(2),'EA222222222IN'),                       // delivered already
  inv('I3','INV-003',D(3),'EA333333333IN',{deliveredManual:true}),// marked delivered by hand
  inv('I4','INV-004',D(4),'EA444444444IN',{invoiceStatus:'Cancelled'}),
  inv('I5','INV-005',D(5),'7D132636790',{dispatchMethod:'dtdc'}),// DTDC, not India Post
  inv('I6','INV-006',D(6),'EA666666666IN, EA777777777IN'),        // two parcels, no data yet
  inv('I7','INV-007',D(7),'EA111111111IN'),                       // same number twice
];
const TD={
  EA111111111IN:{status:'In Transit',updatedAt:iso(NOW-3*864e5)},
  EA222222222IN:{status:'Delivered',deliveredOn:D(1),updatedAt:iso(NOW-2*864e5)},
  '7D132636790':{status:'Delivered',source:'track123',updatedAt:iso(NOW-600e3)},
};
function seed(extra){return Object.assign({vc_inv:INVS,vc_tracking:TD},extra||{});}
const tests=[];const T=(n,f)=>tests.push({n,f});
async function start(sd,vp,hooks){
  sd=sd||seed();
  const be=makeBackend();
  be.sheets.Invoices=sd.vc_inv.map(x=>Object.assign({},x));
  be.sheets.Tracking=Object.entries(sd.vc_tracking||{}).map(([k,v])=>Object.assign({id:k},v));
  const page=await openApp(be,sd,hooks||{});
  await page.route(/cdn\.sheetjs\.com/,r=>r.fulfill({path:XLSX_LOCAL,headers:{'Content-Type':'application/javascript'}}));
  if(vp)await page.setViewportSize(vp);
  await page.waitForTimeout(1500);await waitIdle(page,60000);
  return {be,page};
}
// A fake Downloads folder for the File System Access API (Chrome/Edge on a computer)
async function fakeFolder(page,files){
  await page.evaluate(async(files)=>{
    await new Promise(r=>ensureXLSX(r));
    const mk=f=>{
      let blob;
      if(f.rows){const ws=XLSX.utils.aoa_to_sheet(f.rows);const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,'Sheet1');
        blob=new Blob([XLSX.write(wb,{type:'array',bookType:'xlsx'})]);}
      else blob=new Blob([f.text||'x']);
      const file=new File([blob],f.name,{lastModified:f.mtime});
      return{kind:'file',name:f.name,getFile:async()=>file};
    };
    window.__fsReads=0;
    const entries=files.map(mk);
    window.__fakeDir={kind:'directory',name:'Downloads',__perm:'granted',
      queryPermission:async function(){return this.__perm;},requestPermission:async function(){this.__perm='granted';return 'granted';},
      values:async function*(){window.__fsReads++;for(const e of entries)yield e;}};
    window.showDirectoryPicker=async()=>window.__fakeDir;
  },files);
}
const RESULT_HDR=['Article Number','Article Type','Booked At','Booked On','Destination','Status','Last Event'];

// ── unit ──
T('Unit: the file lists only India Post parcels not yet delivered, newest bill first, each number once',async()=>{
  const {page}=await start();
  try{
    const r=await page.evaluate(()=>vcIpPending());
    assert.deepEqual(r,['EA111111111IN','EA666666666IN','EA777777777IN']);
  }finally{await page.close2();}
});
T('Unit: the file stops at 500 numbers (India Post bulk limit)',async()=>{
  const many=[];for(let i=0;i<620;i++)many.push(inv('M'+i,'INV-M'+i,D(i%300),'EB'+String(100000000+i)+'IN'));
  const {page}=await start(seed({vc_inv:many,vc_tracking:{}}));
  try{const n=await page.evaluate(()=>vcIpPending().length);assert.equal(n,500);}finally{await page.close2();}
});
T('Unit: "last updated" is the newest India Post record; DTDC records do not count',async()=>{
  const {page}=await start();
  try{
    const r=await page.evaluate(()=>vcIpLastUpdate());
    assert.equal(r.slice(0,10),new Date(Date.now()-2*864e5).toISOString().slice(0,10));
  }finally{await page.close2();}
});
T('Unit: only https links on indiapost.gov.in are accepted for the India Post button',async()=>{
  const {page}=await start();
  try{
    const r=await page.evaluate(()=>[
      'https://www.indiapost.gov.in/bulk','https://app.indiapost.gov.in/enterpriseportal/track','https://indiapost.gov.in/x',
      'http://www.indiapost.gov.in/','javascript:alert(1)','https://indiapost.gov.in.evil.com/','https://evil.com/indiapost.gov.in','  ',
      'https://user@indiapost.gov.in.evil.com/'].map(vcIpUrlOk));
    assert.deepEqual(r,[true,true,true,false,false,false,false,false,false]);
  }finally{await page.close2();}
});
T('Unit: a results file needs Article and Status columns',async()=>{
  const {page}=await start();
  try{
    const r=await page.evaluate(h=>[_vcIpIsResults([h]),_vcIpIsResults([['Article Numbers']]),_vcIpIsResults([]),_vcIpIsResults([['Name','Status']])],RESULT_HDR);
    assert.deepEqual(r,[true,false,false,false]);
  }finally{await page.close2();}
});

T('v14.87.0 Unit: file has at least 20 numbers: undelivered first, then the newest delivered ones',async()=>{
  const many=[];
  for(let i=0;i<30;i++)many.push(inv('D'+i,'INV-D'+i,D(10+i),'EC'+String(100000000+i)+'IN'));     // delivered, D0 newest
  many.push(inv('U1','INV-U1',D(50),'ED100000001IN'));                                            // undelivered, old
  many.push(inv('U2','INV-U2',D(40),'ED100000002IN'));
  many.push(inv('X1','INV-X1',D(1),'EE100000001IN',{invoiceStatus:'Cancelled'}));                 // cancelled: never in the file
  const td={};for(let i=0;i<30;i++)td['EC'+String(100000000+i)+'IN']={status:'Delivered',updatedAt:iso(NOW-864e5)};
  const {page}=await start(seed({vc_inv:many,vc_tracking:td}));
  try{
    const r=await page.evaluate(()=>({list:vcIpExportList(),pend:vcIpPending()}));
    assert.deepEqual(r.pend,['ED100000002IN','ED100000001IN'],'button count still only undelivered');
    assert.equal(r.list.length,20);
    assert.deepEqual(r.list.slice(0,2),['ED100000002IN','ED100000001IN']);
    assert.deepEqual(r.list.slice(2,5),['EC100000000IN','EC100000001IN','EC100000002IN']);
    assert.ok(!r.list.includes('EE100000001IN'));
    assert.equal(new Set(r.list).size,20,'no repeats');
  }finally{await page.close2();}
});
T('v14.87.0 Unit: more than 20 undelivered = all of them, no delivered added; fewer than 20 parcels in total = all there are',async()=>{
  const many=[];for(let i=0;i<25;i++)many.push(inv('U'+i,'INV-U'+i,D(i),'EF'+String(100000000+i)+'IN'));
  many.push(inv('DD','INV-DD',D(0),'EG100000000IN'));
  const {page}=await start(seed({vc_inv:many,vc_tracking:{EG100000000IN:{status:'Delivered'}}}));
  try{
    const r=await page.evaluate(()=>vcIpExportList());
    assert.equal(r.length,25);assert.ok(!r.includes('EG100000000IN'));
  }finally{await page.close2();}
  const p2=await start();
  try{assert.equal((await p2.page.evaluate(()=>vcIpExportList())).length,5);}finally{await p2.page.close2();}
});

// ── integration ──
for(const [label,vp] of [['phone',{width:390,height:844}],['computer',{width:1280,height:800}]]){
  T('Update button ('+label+'): opens the saved India Post page and downloads a file of only the undelivered numbers',async()=>{
    const {page}=await start(seed({vc_ip_bulk_url:'https://www.indiapost.gov.in/bulk-track'}),vp);
    try{
      await page.evaluate(()=>{window.__opened=[];window.open=(u,t,f)=>{window.__opened.push([u,t,f]);return{};};
        window.__saved=null;window.vcSaveXlsx=(wb,name)=>{window.__saved={name,rows:XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{header:1})};};});
      await page.evaluate(()=>showSubPage('tracking'));await page.waitForTimeout(400);
      const btn=page.locator('#ipt-update-btn');
      assert.ok(await btn.isVisible(),'Update button visible');
      assert.match(await btn.innerText(),/Update India Post tracking/);
      const box=await btn.boundingBox();assert.ok(box.width<=vp.width,'fits the screen');
      await btn.click();
      await page.waitForFunction(()=>window.__saved,null,{timeout:10000});
      const r=await page.evaluate(()=>({o:window.__opened,s:window.__saved,at:lsGet('vc_ip_export_at',0),step:document.getElementById('ipt-next-step')?.offsetParent!==null}));
      assert.equal(r.o.length,1);assert.equal(r.o[0][0],'https://www.indiapost.gov.in/bulk-track');assert.match(String(r.o[0][2]||''),/noopener/);
      assert.deepEqual(r.s.rows,[['Article Numbers'],['EA111111111IN'],['EA666666666IN'],['EA777777777IN'],['EA222222222IN'],['EA333333333IN']]);
      assert.ok(Date.now()-r.at<60000,'export time saved');
      assert.ok(r.step,'next-step box shown');
      assert.deepEqual(page.errors,[]);
    }finally{await page.close2();}
  });
}
T('Update button with no link saved: still downloads the file and asks for the link (nothing opened)',async()=>{
  const {page}=await start();
  try{
    await page.evaluate(()=>{window.__opened=[];window.open=(u)=>{window.__opened.push(u);return{};};window.__saved=null;window.vcSaveXlsx=(wb,name)=>{window.__saved=name;};});
    await page.evaluate(()=>showSubPage('tracking'));await page.waitForTimeout(300);
    await page.click('#ipt-update-btn');
    await page.waitForFunction(()=>window.__saved,null,{timeout:10000});
    const r=await page.evaluate(()=>({o:window.__opened,inp:document.getElementById('ipt-url-row')?.offsetParent!==null}));
    assert.deepEqual(r.o,[]);assert.ok(r.inp,'link box shown');
    await page.fill('#ipt-url-input','javascript:alert(1)');await page.click('#ipt-url-save');
    assert.equal(await page.evaluate(()=>lsGet('vc_ip_bulk_url','')),'','bad link refused');
    await page.fill('#ipt-url-input','https://www.indiapost.gov.in/bulk');await page.click('#ipt-url-save');
    assert.equal(await page.evaluate(()=>lsGet('vc_ip_bulk_url','')),'https://www.indiapost.gov.in/bulk');
  }finally{await page.close2();}
});
T('Nothing to check: all India Post parcels delivered means no file and a clear message',async()=>{
  const {page}=await start(seed({vc_inv:[INVS[1]]}));
  try{
    await page.evaluate(()=>{window.__saved=null;window.vcSaveXlsx=()=>{window.__saved=1;};window.__t=[];const o=toast;window.toast=(m,d)=>{window.__t.push(m);o(m,d);};});
    await page.evaluate(()=>exportTrackingTemplate());await page.waitForTimeout(1500);
    const r=await page.evaluate(()=>({s:window.__saved,t:window.__t.join('|')}));
    assert.equal(r.s,null);assert.match(r.t,/delivered/i);
  }finally{await page.close2();}
});
T('Auto-import: coming back to the app picks up the new results file from Downloads, once',async()=>{
  const {page,be}=await start(seed(),{width:1280,height:800});
  try{
    const exportAt=Date.now()-60000;
    await page.evaluate(a=>lsSet('vc_ip_export_at',a),exportAt);
    await fakeFolder(page,[
      {name:'old-results.xlsx',mtime:exportAt-864e5,rows:[RESULT_HDR,['EA111111111IN','','','','','Delivered','']]},     // before the export: ignored
      {name:'Vismaad_Tracking_11-Dec-2026.xlsx',mtime:exportAt+1000,rows:[['Article Numbers'],['EA111111111IN']]},        // our own export: ignored
      {name:'notes.txt',mtime:exportAt+2000,text:'hello'},
      {name:'bulk-articles-tracking.xlsx',mtime:exportAt+30000,rows:[RESULT_HDR,
        ['EA111111111IN','Parcel','Patiala','05-12-2026','Delhi','Delivered','Item delivered'],
        ['EA222222222IN','Parcel','Patiala','04-12-2026','Delhi','In Transit',''],   // never downgrade Delivered
        ['EA666666666IN','','','','','N/A','']]},                                    // no data: ignored
    ]);
    await page.evaluate(()=>showSubPage('tracking'));await page.waitForTimeout(300);
    await page.evaluate(()=>vcIpConnectFolder());await page.waitForTimeout(300);
    await page.evaluate(()=>window.dispatchEvent(new Event('focus')));
    await page.waitForFunction(()=>/^delivered$/i.test((tdGet('EA111111111IN')||{}).status||''),null,{timeout:10000});
    const r=await page.evaluate(()=>({a:tdGet('EA111111111IN').status,b:tdGet('EA222222222IN').status,c:tdGet('EA666666666IN')}));
    assert.equal(r.a,'Delivered');assert.equal(r.b,'Delivered');assert.equal(r.c,undefined);
    await page.waitForTimeout(1500);
    assert.ok(be.sheets.Tracking.some(x=>x.id==='EA111111111IN'&&x.status==='Delivered'),'uploaded to the sheet');
    // second return to the app: same file not imported again
    await page.evaluate(()=>{trackingData['EA111111111IN'].status='In Transit';});
    await page.evaluate(()=>window.dispatchEvent(new Event('focus')));await page.waitForTimeout(1200);
    assert.equal(await page.evaluate(()=>tdGet('EA111111111IN').status),'In Transit','same file not imported twice');
    assert.deepEqual(page.errors,[]);
  }finally{await page.close2();}
});
T('Auto-import: does nothing without a recent export, or when folder permission is not granted',async()=>{
  const {page}=await start(seed(),{width:1280,height:800});
  try{
    await fakeFolder(page,[{name:'r.xlsx',mtime:Date.now(),rows:[RESULT_HDR,['EA111111111IN','','','','','Delivered','']]}]);
    await page.evaluate(()=>vcIpConnectFolder());await page.waitForTimeout(200);
    await page.evaluate(()=>lsSet('vc_ip_export_at',0));
    await page.evaluate(()=>window.dispatchEvent(new Event('focus')));await page.waitForTimeout(1000);
    assert.equal(await page.evaluate(()=>tdGet('EA111111111IN').status),'In Transit','no export = no auto import');
    await page.evaluate(()=>{lsSet('vc_ip_export_at',Date.now()-5000);window.__fakeDir.__perm='prompt';});
    await page.evaluate(()=>window.dispatchEvent(new Event('focus')));await page.waitForTimeout(1000);
    assert.equal(await page.evaluate(()=>tdGet('EA111111111IN').status),'In Transit','no permission = nothing read');
    assert.equal(await page.evaluate(()=>window.__fsReads),0);
    await page.evaluate(()=>showSubPage('tracking'));await page.waitForTimeout(300);
    assert.ok(await page.locator('#ipt-allow-btn').isVisible(),'"Allow Downloads check" button shown');
    await page.click('#ipt-allow-btn');
    await page.waitForFunction(()=>/^delivered$/i.test((tdGet('EA111111111IN')||{}).status||''),null,{timeout:10000});
  }finally{await page.close2();}
});
T('Phone (no folder access): no Connect Downloads button; Import results still there',async()=>{
  const {page}=await start(seed(),{width:390,height:844},{});
  try{
    await page.evaluate(()=>{delete window.showDirectoryPicker;});
    await page.evaluate(()=>showSubPage('tracking'));await page.waitForTimeout(300);
    const r=await page.evaluate(()=>({c:!!document.getElementById('ipt-connect-btn'),i:!!document.querySelector('[onclick*="tracking-import"]')}));
    assert.equal(r.c,false);assert.equal(r.i,true);
  }finally{await page.close2();}
});
T('Drag a results file onto the India Post card imports it',async()=>{
  const {page}=await start(seed(),{width:1280,height:800});
  try{
    await page.evaluate(()=>showSubPage('tracking'));await page.waitForTimeout(300);
    await page.evaluate(async(h)=>{
      await new Promise(r=>ensureXLSX(r));
      const ws=XLSX.utils.aoa_to_sheet([h,['EA666666666IN','Parcel','Patiala','06-12-2026','Delhi','In Transit','Bag dispatched']]);
      const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,'Sheet1');
      const f=new File([XLSX.write(wb,{type:'array',bookType:'xlsx'})],'res.xlsx');
      const dt=new DataTransfer();dt.items.add(f);
      document.getElementById('ipt-card').dispatchEvent(new DragEvent('drop',{dataTransfer:dt,bubbles:true,cancelable:true}));
    },RESULT_HDR);
    await page.waitForFunction(()=>(tdGet('EA666666666IN')||{}).status==='In Transit',null,{timeout:10000});
  }finally{await page.close2();}
});
T('Imported file with a stored-text attack is shown as plain text',async()=>{
  const {page}=await start(seed(),{width:1280,height:800});
  try{
    await page.evaluate(()=>showSubPage('tracking'));await page.waitForTimeout(300);
    await page.evaluate(async(h)=>{
      await new Promise(r=>ensureXLSX(r));
      const ws=XLSX.utils.aoa_to_sheet([h,['EA666666666IN','<img src=x onerror="window.__xss=1">','','','<script>window.__xss=2</script>','In Transit','<b onmouseover=x>e</b>']]);
      const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,'Sheet1');
      await vcIpImportFile(new File([XLSX.write(wb,{type:'array',bookType:'xlsx'})],'res.xlsx'),{auto:false});
    },RESULT_HDR);
    await page.waitForTimeout(800);
    await page.evaluate(()=>{renderTrackingPage();showPage('dash');renderDashboard();});await page.waitForTimeout(500);
    assert.equal(await page.evaluate(()=>window.__xss),undefined);
  }finally{await page.close2();}
});
for(const [label,vp] of [['phone',{width:390,height:844}],['computer',{width:1280,height:800}]]){
  T('Home reminder ('+label+'): shows when India Post was last updated and how many parcels are waiting',async()=>{
    const {page}=await start(seed(),vp);
    try{
      await page.evaluate(()=>{showPage('dash');renderDashboard();});await page.waitForTimeout(400);
      const el=page.locator('#dash-ip-note');
      assert.ok(await el.isVisible());
      const t=await el.innerText();
      assert.match(t,/India Post updated 2 days ago/);assert.match(t,/3 parcels not delivered/);
      const box=await el.boundingBox();assert.ok(box.x>=0&&box.x+box.width<=vp.width,'fits the screen');
      await el.click();await page.waitForTimeout(300);
      assert.ok(await page.evaluate(()=>!!document.getElementById('ipt-update-btn')),'tap opens Tracking page');
    }finally{await page.close2();}
  });
}
T('Home reminder hidden when every India Post parcel is delivered',async()=>{
  const {page}=await start(seed({vc_inv:[INVS[1],INVS[4]]}));
  try{
    await page.evaluate(()=>{showPage('dash');renderDashboard();});await page.waitForTimeout(400);
    assert.equal(await page.locator('#dash-ip-note').isVisible(),false);
  }finally{await page.close2();}
});

(async()=>{
  let pass=0,fail=0;const only=process.argv[2];
  for(const t of tests){
    if(only&&!t.n.includes(only))continue;
    try{await t.f();pass++;console.log('PASS',t.n);}catch(e){fail++;console.log('FAIL',t.n,'\n   ',e.message.split('\n').slice(0,4).join('\n    '));}
  }
  console.log(`\n${pass} passed, ${fail} failed`);process.exit(fail?1:0);
})();
