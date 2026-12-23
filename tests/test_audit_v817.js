// v15.17.0 audit fixes. Unit, integration (real browser, fake sheet) and security checks. Made-up data only.
const {makeBackend,openApp,waitIdle}=require('./harness');
const {chromium}=require('/opt/node22/lib/node_modules/playwright');
const assert=require('assert'),fs=require('fs'),path=require('path'),vm=require('vm');
const APP=process.env.APP||require('path').join(__dirname,'..','index.html'),ROOT=path.dirname(APP);
const GS=process.env.GS||ROOT+'/apps-script/Code.gs',CAT=process.env.CAT||ROOT+'/catalogue.html';
const SRC=fs.readFileSync(APP,'utf8');
const NOW=Date.now(),iso=d=>new Date(NOW-d*864e5).toISOString(),day=d=>iso(d).slice(0,10);
const bill=(id,o={})=>({id,invNo:'INV/2026-27/'+id,invDate:day(2),grandTotal:1050,shipping:0,shippingCost:0,discount:0,isGST:false,invoiceStatus:'Active',status:'Pending',isShipped:false,custName:'Buyer '+id,custPhone:'9800000000',custState:'Punjab',channel:'WhatsApp',dispatchMethod:'indiapost',itemsArr:[{id:1,prodNo:'',desc:'Suit',hsn:'540754',qty:1,unitPrice:1050,discType:'rs',disc:0}],invUpdatedAt:iso(2),...o});
async function start(seed={},be=makeBackend(),hooks){
  const p=await openApp(be,seed,hooks);p.be=be;await p.waitForTimeout(1200);await waitIdle(p,60000);
  await p.evaluate(()=>{checkReviewPopup=()=>{};checkFollowupPopup=()=>{};document.querySelectorAll('.modal-bg.open').forEach(x=>x.classList.remove('open'));});
  return p;
}
const tests=[];
const A=(n,seed,f,mk)=>tests.push([n,async()=>{const p=await start(seed(),mk?mk():undefined);try{await f(p);assert.deepEqual(p.errors,[]);}finally{await p.close2();}}]);
const S=(n,f)=>tests.push([n,f]);

// 1. New dropship supplier from bulk marking
A('Bulk dropship with a NEW supplier keeps the supplier list a list',()=>({vc_inv:[bill('1')]}),async p=>{
  const r=await p.evaluate(()=>{_bulkDSRun([invoices[0]],'Fresh Supplier',true);const v=lsGet('vc_sup',null);return{arr:Array.isArray(v),names:Array.isArray(v)?v.map(s=>s.name):typeof v};});
  assert.equal(r.arr,true,JSON.stringify(r));assert.deepEqual(r.names,['Fresh Supplier']);
  // app closed and opened again before the next sync
  await p.reload({waitUntil:'domcontentloaded'});await p.waitForTimeout(1200);await waitIdle(p,60000);
  assert.deepEqual(await p.evaluate(()=>[Array.isArray(suppliers),suppliers.length]),[true,1]);
});
S('A phone that already holds the badly saved list recovers it; junk becomes an empty list',async()=>{
  for(const [seed,n] of [[JSON.stringify([{id:'s1',name:'Old Supplier',updatedAt:iso(1)}]),1],['not a list',0],[{a:1},0],[42,0]]){
    const p=await start({vc_sup:seed});
    try{assert.deepEqual(await p.evaluate(()=>[Array.isArray(suppliers),suppliers.length]),[true,n],String(seed));assert.deepEqual(p.errors,[]);}finally{await p.close2();}
  }
});
// 2. Payment mode of a supplier bill
A('Supplier bill payment saves the mode that was picked, and leaves the invoice form alone',()=>({vc_sup:[{id:'s1',name:'Sup',updatedAt:iso(1)}],vc_bills:[{id:'b1',supId:'s1',billNo:'9',date:day(3),amount:1000,payments:[],updatedAt:iso(3)}]}),async p=>{
  await p.evaluate(()=>{document.getElementById('pay-mode').value='COD';openPayModal('b1');});
  assert.equal(await p.locator('#pay-modal select').inputValue(),'UPI');
  await p.locator('#pay-modal select').selectOption('Cash');await p.fill('#pay-amount','400');
  await p.evaluate(()=>savePayment());
  const r=await p.evaluate(()=>({pay:bills[0].payments.map(x=>[x.mode,x.amount]),form:document.getElementById('pay-mode').value}));
  assert.deepEqual(r,{pay:[['Cash',400]],form:'COD'});
  await p.waitForTimeout(500);assert.equal(JSON.parse(p.be.sheets.Bills[0].payments)[0].mode,'Cash');
  // second payment starts at UPI again
  await p.evaluate(()=>{openPayModal('b1');savePayment();});assert.deepEqual(await p.evaluate(()=>bills[0].payments.map(x=>x.mode)),['Cash','UPI']);
});
S('No two fixed boxes on the page share an id',()=>{
  const b=SRC.slice(SRC.indexOf('<body'));const h=b.slice(0,b.indexOf('<script'));const c={};
  for(const m of h.matchAll(/\bid="([^"$]+)"/g))c[m[1]]=(c[m[1]]||0)+1;
  assert.deepEqual(Object.keys(c).filter(k=>c[k]>1),[]);
});
// 3. Security: hostile text in bill and credit note numbers, names, notes
const X='<img src=x onerror="window.__x=1">',Q='"><img src=x onerror=window.__x=1>';
A('Security: hostile bill number, credit note number, name and notes are shown as text',()=>({
  vc_inv:[bill('1',{invNo:'N1'+X,custName:'C'+Q,notes:'n'+Q}),bill('2'+Q)],
  vc_stk:[{prodNo:5,name:'Suit',qty:3,qtySold:0,qtyOriginal:3,cost:1,sellPrice:2,updatedAt:iso(1)}],
  vc_cn:[{id:'c1',cnNo:'CN'+X,refInvId:'1',refInvNo:'N1',cnDate:day(1),creditAmount:10,reason:'Return',updatedAt:iso(1)}]}),async p=>{
  const bad=async w=>{await p.waitForTimeout(250);assert.equal(await p.evaluate(()=>window.__x||0),0,'ran in '+w);assert.equal(await p.locator('img[src="x"]').count(),0,'tag in '+w);await p.evaluate(()=>document.querySelectorAll('.modal-bg.open,#confirm-modal').forEach(m=>m.classList.remove('open')));};
  await p.evaluate(()=>showPage('sales',document.getElementById('bnav-sales')));await bad('sales list');
  const ix=await p.evaluate(()=>salesFiltered.findIndex(i=>i.id==='1'));
  await p.evaluate(i=>deleteInvoiceByIdx(i),ix);await bad('delete question');
  await p.evaluate(i=>openInvStatusModal(salesFiltered[i]),ix);await bad('status question');
  const be=await p.evaluate(()=>{const d=document.createElement('div');d.innerHTML=buildBulkEditPage();document.body.appendChild(d);const v=[...d.querySelectorAll('[id^=be-name-]')].map(x=>x.value).sort();d.remove();return v;});await bad('bulk edit');
  assert.ok(be.some(v=>v.startsWith('C"><img')),'the name itself is kept: '+be);
  await p.evaluate(()=>{const c=creditNotes[0];if(c)printCreditNote(c);});await bad('credit note print');
  await p.evaluate(()=>{_editingProdNo=5;_openMarkSoldInvoiceSelector();});await bad('link list');
  assert.equal(await p.locator('#iem-inv-select option').count(),3);
  await p.evaluate(()=>{document.getElementById('iem-inv-select').value='1';confirmMarkSoldLinked();});await bad('link question');
});
S('Security: every place that shows a bill or credit note number in a page escapes it',()=>{
  const code=SRC.slice(SRC.indexOf('-->'));
  for(const s of ["<strong>'+(inv.invNo||'')+'</strong>","<strong>'+(refInv.invNo||'')+'</strong>","'Delete '+(inv.invNo||'this record')","'<br/>to invoice '+(inv.invNo||inv.id)","#c0392b;\">'+cn.cnNo+","</strong> ${cn.cnNo}</div>","'\">' + (i.invNo||i.id)"])assert.ok(!code.includes(s),s);
  assert.ok(!/value="\$\{\(inv\.(custName|notes)\|\|''\)\.replace\(/.test(code),'bulk edit boxes');
});
// 4. Date on the separate print page
S('Separate print page uses the date in India, not London, just after midnight',async()=>{
  const b=await chromium.launch();
  try{
    const c=await b.newContext({timezoneId:'Asia/Kolkata'}),p=await c.newPage();
    const html=SRC.match(/\\nfunction today\(\)\{.*?\}\\n'\+fns/)||SRC.match(/today\.toString\(\)/);
    assert.ok(html);await p.goto('about:blank');await p.clock.install({time:new Date('2026-12-23T20:00:00Z')}); // 1:30 am on the 24th in India
    const src=/today\.toString\(\)/.test(SRC)?SRC.match(/^function today\(\)\{[\s\S]*?^\}/m)[0]:SRC.match(/function today\(\)\{return new Date\(\)\.toISOString\(\)\.slice\(0,10\);\}/)[0];
    assert.equal(await p.evaluate(s=>(0,eval)('('+s+')')(),src),'2026-12-24');
  }finally{await b.close();}
});
A('Separate print page is still built with its own date and PDF name',()=>({vc_inv:[bill('1')]}),async p=>{
  const h=await p.evaluate(()=>{document.getElementById('print-area').innerHTML='<div class="print-page">x</div>';return _vcBuildPrintPage('A');});
  const m=h.match(/<script>(var VC_SP=[\s\S]*?)<\/script>/)[1];
  assert.equal((m.match(/function today\(/g)||[]).length,1);const cx={window:{},document:{}};vm.createContext(cx);
  assert.match(vm.runInContext(m+'\n;_vcPdfName("")',cx),/^Vismaad-\d{4}-\d{2}-\d{2}\.pdf$/);
});
// 5. Catalogue
async function cat(answer){
  const b=await chromium.launch(),p=await(await b.newContext({viewport:{width:390,height:844}})).newPage();const errs=[];p.on('pageerror',e=>errs.push(e.message));
  await p.route('**/*',r=>{const u=r.request().url();
    if(u==='http://shop/catalogue.html')return r.fulfill({body:fs.readFileSync(CAT),contentType:'text/html'});
    if(/^https:\/\/script\.google/.test(u)){const q=Object.fromEntries(new URL(u).searchParams);if(!q.callback)return r.fulfill({body:'{}'});return r.fulfill({body:q.callback+'('+JSON.stringify(q.sheet==='CatSettings'&&answer.settingsOk!==false?{rows:[]}:answer.d)+')',contentType:'text/javascript'});}
    return r.abort();});
  await p.goto('http://shop/catalogue.html');await p.waitForTimeout(1500);const t=await p.locator('body').innerText();await b.close();return{t,errs};
}
S('Catalogue: a sheet error shows "try again", never "coming soon"; an empty catalogue still says coming soon',async()=>{
  for(const d of [{error:'Service error'},null,{},{rows:'x'}]){const r=await cat({d,settingsOk:false});assert.match(r.t,/try refreshing/i,JSON.stringify(d)+r.t.slice(0,200));assert.ok(!/coming soon/i.test(r.t));assert.deepEqual(r.errs,[]);}
  const e=await cat({d:{rows:[]}});assert.match(e.t,/coming soon/i);assert.ok(!/try refreshing/i.test(e.t));
});
// 6. A tab the sheet could not read
function gs(fail){
  const src=fs.readFileSync(GS,'utf8'),ctx={console,Date};vm.createContext(ctx);
  const at=src.indexOf('function readAllSheets'),to=src.indexOf('// ── v3: Archive pre-GST rows');
  vm.runInContext("const ALL_SHEETS=['Invoices','Tracking'];const isPrivateTab=n=>n==='Devices';let FAIL="+JSON.stringify(fail)+";const readSheet=n=>{if(FAIL.includes(n))throw new Error('Service Spreadsheets timed out');return{rows:[{id:n}]}};"+src.slice(at,to),ctx);return ctx;
}
S('Sheet: a tab that cannot be read is an error, not an empty tab',()=>{
  for(const since of ['','2026-12-01T00:00:00.000Z']){
    let r=gs(['Tracking']).readAllSheets(since);assert.match(r.error||'',/Tracking/);assert.equal(r.sheets,undefined);assert.equal(r.now,undefined);
    r=gs(['PayRecs']).readChanges('PayClaims,PayRecs',since);assert.match(r.error||'',/PayRecs/);assert.equal(r.now,undefined);
  }
  const ok=gs([]);assert.equal(ok.readAllSheets('').ok,true);assert.deepEqual(Object.keys(ok.readAllSheets('').sheets),['Invoices','Tracking']);assert.equal(ok.readChanges('PayClaims','').ok,true);
  assert.match(ok.readChanges('Devices','').error,/cannot be used/);
});
S('App: when the sheet answers with an error, nothing is lost and quick sync does not move on',async()=>{
  const be=makeBackend();be.sheets.Invoices=[{...bill('7'),itemsArr:JSON.stringify(bill('7').itemsArr)}];
  const g=be.handleGet;be.fail=true;be.handleGet=u=>{const q=Object.fromEntries(new URL(u).searchParams);if(be.fail&&(q.action==='readAll'||q.action==='changes'))return{status:200,body:q.callback+'({"error":"Could not read the Tracking tab"})'};if(q.action==='readAll')return{status:200,body:q.callback+'('+JSON.stringify({ok:true,sheets:be.sheets,now:new Date().toISOString(),delta:false})+')'};return g(u);};
  const p=await start({},be);
  try{
    assert.equal(await p.evaluate(()=>invoices.length),1,'read tab by tab instead');
    assert.ok(!await p.evaluate(()=>(lsGet('vc_qs_cur',{})||{}).main),'the bookmark must not move');
    be.fail=false;await p.evaluate(()=>syncAll(true));await waitIdle(p,60000);
    assert.ok(await p.evaluate(()=>(lsGet('vc_qs_cur',{})||{}).main));assert.deepEqual(p.errors,[]);
  }finally{await p.close2();}
});
// 7. Unused code
S('The old whole-sheet reader is gone, the new one stays',()=>{const code=SRC.slice(SRC.indexOf('-->'));assert.ok(!/\bgsReadAll\b/.test(code));assert.ok(/function gsReadAllQ/.test(code));});

(async()=>{let bad=0,i=0;const q=tests.filter(t=>!process.env.ONLY||t[0].includes(process.env.ONLY));
  await Promise.all([0,1,2].map(async()=>{while(i<q.length){const [n,f]=q[i++];try{await f();console.log('PASS',n);}catch(e){bad++;console.log('FAIL',n,'\n   ',String(e.message).split('\n').slice(0,6).join(' '));}}}));
  console.log(q.length-bad+' passed, '+bad+' failed');process.exit(bad?1:0);})();
