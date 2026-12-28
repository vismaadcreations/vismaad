// v15.55.0: bill text keeps its set size on iPhone (no automatic enlarging), calmer bill lines, phone shown once, no pictures.
// The enlarging itself happens only on a real iPhone; here every way a print or PDF is made is checked for the rule that stops it.
const {makeBackend,openApp,waitIdle}=require('./harness');
const assert=require('assert');
const S0={address:'Shop 12, Main Bazaar, Amritsar, Punjab 143001',phone:'9999999999',bizName:'T',upiId:'x@upi',upiName:'T',gstin:'03ABCDE1234F1Z5',gstEnabled:true};
const tests=[];
const U=(n,f)=>tests.push({n,f:async()=>{
  const page=await openApp(makeBackend(),{vc_s:S0});
  try{await page.waitForTimeout(1200);await waitIdle(page,60000);
    await page.evaluate(()=>{window.print=()=>{};window.open=()=>null;});
    await f(page);assert.deepEqual(page.errors,[]);}finally{await page.close2();}}});
const ITEM={id:1,prodNo:'',desc:'Test Pashmina',hsn:'511211',qty:2,unitPrice:895,discType:'rs',discVal:''};
const INV=o=>Object.assign({id:'I1',invNo:'INV/2026-27/900',invDate:'2026-12-28',fy:'2026-27',isGST:true,custName:'Test Customer',custPhone:'9876543210',custWhatsapp:'+91 98765 43210',
  custAddress:'House 1, Test Road',custState:'Punjab',isIntra:true,dispatchMethod:'indiapost',dispatchDate:'2026-12-29',shipping:100,discount:30.02,qrAdj:0.02,grandTotal:1859.98,itemsArr:[ITEM],gstin:'03ABCDE1234F1Z5'},o||{});
const bill=(p,o)=>p.evaluate(i=>{const d=document.createElement('div');d.innerHTML=buildInvoiceHTML(i);
  return{html:d.innerHTML,text:d.textContent.replace(/\s+/g,' '),rows:[...d.querySelectorAll('table')][0]?[...d.querySelector('tbody').rows].map(r=>[...r.cells].map(c=>c.textContent.trim())):[]};},INV(o));
const adj=`(e=>{const c=(e.ownerDocument.defaultView||window).getComputedStyle(e);return c.webkitTextSizeAdjust||c.textSizeAdjust;})`;
const allFixed=(p,sel)=>p.evaluate(([sel,f])=>{const g=eval(f),l=[...document.querySelectorAll(sel)];return{n:l.length,bad:l.filter(e=>g(e)!=='100%').length};},[sel,adj]);

// ── 1. no automatic enlarging, on every way a print is made ──
U('Bill printed in place, and its preview: text size is fixed',async p=>{
  await p.evaluate(i=>{const h=buildInvoiceHTML(i);document.getElementById('print-area').innerHTML='<div class="print-page">'+h+'</div>';document.getElementById('inv-preview-html').innerHTML=h;},INV());
  for(const s of ['#print-area td, #print-area div','#inv-preview-html td, #inv-preview-html div']){const r=await allFixed(p,s);assert.ok(r.n>10,s);assert.equal(r.bad,0,s);}
});
U('Bill PDF for WhatsApp: fixed in the frame it is drawn in, and in the copy the PDF tool makes of it',async p=>{
  const r=await p.evaluate(async([i,f])=>{
    const g=eval(f),out={clone:[0,0]};const lib=window._vcLib;
    window._vcLib=(id,w)=>{lib(id,w);if(id==='vc-lib-h2c'){const h=w.html2canvas;w.html2canvas=(el,o)=>h(el,Object.assign({},o,{onclone:d=>{const l=[...d.querySelectorAll('#print-area td, #print-area div')];out.clone=[l.length,l.filter(e=>g(e)!=='100%').length];}}));}};
    const b=await _vcInvPdfBlob(i);window._vcLib=lib;
    const l=[...document.getElementById('vc-pdfwa-frame').contentDocument.querySelectorAll('#print-area td, #print-area div')];
    out.frame=[l.length,l.filter(e=>g(e)!=='100%').length];out.size=b.size;return out;},[INV(),adj]);
  assert.ok(r.frame[0]>10&&r.clone[0]>10,JSON.stringify(r));assert.equal(r.frame[1],0);assert.equal(r.clone[1],0);assert.ok(r.size>5000);
});
U('Labels, price lists, Sales Book (printed in the app): text size is fixed',async p=>{
  await p.evaluate(()=>vcPrintInApp('.x{font-size:9px}','<div class="x"><table><tr><td>A long line of address text</td></tr></table></div>',{name:'t'}));
  const r=await allFixed(p,'#vc-pdoc, #vc-pdoc *');assert.ok(r.n>3);assert.equal(r.bad,0);
});
U('Print page for Safari (print.html link) and the Save as PDF page carry the rule',async p=>{
  const r=await p.evaluate(i=>{document.getElementById('print-area').innerHTML=buildInvoiceHTML(i);return{a:_vcPrintPayload('x').css,b:_vcBuildPrintPage('x')};},INV());
  for(const k of ['a','b'])assert.ok(/#print-area[^{}]*\{[^}]*-webkit-text-size-adjust:100%/.test(r[k]),k);
});
U('print.html really shows the bill with a fixed text size',async p=>{
  const link=await p.evaluate(i=>{document.getElementById('print-area').innerHTML=buildInvoiceHTML(i);return new URL('print.html',location.href).href+'#'+_vcB64u(JSON.stringify(_vcPrintPayload('x')));},INV());
  const q=await p.context().newPage();await q.goto(link);await q.waitForSelector('#print-area td',{state:'attached'});
  const r=await allFixed(q,'#print-area td, #print-area div');assert.ok(r.n>10);assert.equal(r.bad,0);
});
U('Label page of its own (iPhone Safari): text size is fixed',async p=>{
  const h=await p.evaluate(async()=>{let u;const o=window._vcOpenPage;window._vcOpenPage=x=>{u=x;};_vcLegacyPage('td{font-size:9px}','<table><tr><td>x</td></tr></table>',{script:''});window._vcOpenPage=o;return (await fetch(u)).text();});
  assert.ok(/html\{[^}]*-webkit-text-size-adjust:100%/.test(h),h.slice(0,700));
});

// ── 2, 3. sizes ──
U('Discount, adjustment and shipping lines are the size of the suit rows; words small, TOTAL biggest',async p=>{
  const r=await p.evaluate(i=>{const a=document.getElementById('inv-preview-html');document.getElementById('inv-preview-section').style.display='block';a.innerHTML=buildInvoiceHTML(i);
    const fs=e=>parseFloat(getComputedStyle(e).fontSize);const tb=a.querySelector('[data-bill-total]');
    return{cells:[...a.querySelector('tbody').querySelectorAll('td')].map(fs),words:fs(tb.querySelector('[data-bill-words]')),total:fs(tb.querySelector('[data-bill-total-amt]'))};},INV());
  assert.equal(new Set(r.cells).size,1,r.cells.join());assert.ok(r.words<=10,'words '+r.words);assert.ok(r.total>=2*r.words);
});

// ── 4. phone once ──
for(const [n,ph,wa,want] of [
  ['same number, written differently','9876543210','+91 98765 43210',['9876543210']],
  ['same number with a leading 0','09876543210','98765-43210',['09876543210']],
  ['two different numbers','9876543210','9123456789',['9876543210','WhatsApp: 9123456789']],
  ['only WhatsApp','','9123456789',['WhatsApp: 9123456789']],
  ['only phone','9876543210','',['9876543210']],
  ['foreign number, same','+44 7700 900123','447700900123',['+44 7700 900123']],
  ['number saved as a number, not text',9876543210,'919876543210',['9876543210']],
  ['words that are not numbers are both kept','ask brother','ask sister',['ask brother','WhatsApp: ask sister']],
  ['none','','',[]]])
  U('Phone: '+n,async p=>{
    const h=(await bill(p,{custPhone:ph,custWhatsapp:wa})).html;
    const seg=h.slice(h.indexOf('Test Customer</div>'),h.indexOf('House 1, Test Road')).replace(/^.*?<div[^>]*>/s,'');
    assert.deepEqual(seg.split(/<br\/?>/).map(s=>s.trim()).filter(Boolean),want);
  });

// ── 5, 6. wording and shipping ──
U('Simple bill lines: Shipping, Discount, UPI adjustment, with no number or quantity',async p=>{
  const r=(await bill(p)).rows;
  assert.deepEqual(r,[['1','Test Pashmina','2','₹895.00','₹1,790.00'],['Shipping','₹100.00'],['Discount','−₹30.00'],['UPI adjustment','−₹0.02']]);
});
U('No "pre-GST" and no "Less:" on any bill; coupon and overall discount named',async p=>{
  const it=[Object.assign({},ITEM,{discVal:'50'})];
  for(const g of ['','03AAAAA0000A1Z5']){
    const t=(await bill(p,{custGstin:g,itemsArr:it,cpnCode:'VC10',cpnAmt:10,discount:80.02,grandTotal:1809.98})).text;
    assert.ok(!/pre-GST|Less:/.test(t),t);['Overall discount','Coupon VC10','UPI adjustment'].forEach(s=>assert.ok(t.includes(s),s));
  }
});
U('GST: every value of Rule 46 is still on the simple bill, and adds up',async p=>{
  const t=(await bill(p)).text;
  ['Tax Invoice','03ABCDE1234F1Z5','INV/2026-27/900','28-12-2026','Test Customer','House 1, Test Road','Punjab (03)','Taxable value ₹1,676.17','CGST 2.5% ₹41.91','SGST 2.5% ₹41.91',
   'Shipping (SAC 9965) taxable ₹84.75','CGST 9% ₹7.63','SGST 9% ₹7.63','HSN 511211','Place of supply: Punjab (03)','Reverse charge: No','₹1,859.98'].forEach(s=>assert.ok(t.includes(s),'missing '+s+'\n'+t));
});
U('Buyer with GSTIN: full layout kept; shipping keeps SAC, taxable and amount',async p=>{
  const b=await bill(p,{custGstin:'03AAAAA0000A1Z5'});
  assert.ok(/GST Summary/.test(b.text)&&/Place of Supply/.test(b.text)&&/Buyer GSTIN/.test(b.text));
  assert.deepEqual(b.rows[1],['','Shipping','9965','','','₹84.75','₹100.00']);assert.equal(b.rows[0].length,7);
});
U('Shipping line lines up when a suit has its own discount (both layouts), and keeps the parcel number',async p=>{
  for(const g of ['','03AAAAA0000A1Z5']){
    const w=await p.evaluate(i=>{const d=document.createElement('div');d.innerHTML=buildInvoiceHTML(i);const t=d.querySelector('table'),n=r=>[...r.cells].reduce((s,c)=>s+c.colSpan,0);return{h:n(t.tHead.rows[0]),b:[...t.tBodies[0].rows].map(n),t:d.textContent};},
      INV({custGstin:g,tracking:'CP000000000IN',itemsArr:[Object.assign({},ITEM,{discVal:'20'})]}));
    assert.ok(w.b.every(x=>x===w.h),JSON.stringify([w.h,w.b]));assert.ok(w.t.includes('CP000000000IN'));
  }
});
U('Bill of Supply and order slip use the same lines',async p=>{
  assert.deepEqual((await bill(p,{isGST:false})).rows[1],['Shipping','₹100.00']);
  assert.deepEqual((await bill(p,{slip:true})).rows[1],['Shipping','₹100.00']);
});

// ── 7. no pictures ──
U('No phone, chat, calendar or other small pictures on any bill or slip',async p=>{
  for(const o of [{},{tracking:'CP000000000IN'},{dispatchMethod:'walkin'},{dispatchMethod:'hand'},{custGstin:'03AAAAA0000A1Z5'},{slip:true},{isGST:false},{custWhatsapp:'9123456789'}]){
    const b=await bill(p,o);assert.ok(!/\p{Extended_Pictographic}/u.test(b.html),JSON.stringify(o));
  }
});
// ── dispatch date is not on the bill ──
U('No dispatch date on any bill or slip; courier, parcel number and the bill date stay',async p=>{
  for(const g of ['','03AAAAA0000A1Z5'])for(const m of ['indiapost','courier','hand','walkin','']){
    const t=(await bill(p,{custGstin:g,dispatchMethod:m,courierName:'Test Courier',tracking:m==='indiapost'?'CP000000000IN':''})).text;
    assert.ok(!t.includes('29-12-2026'),m);assert.ok(t.includes('28-12-2026'));
    const w={indiapost:'India Post Parcel',courier:'Test Courier',hand:'Hand Delivery',walkin:'Walk-in / Collected in person'}[m];if(w)assert.ok(t.includes(w),m);
    if(m==='indiapost')assert.ok(t.includes('Dispatched Via')&&t.includes('CP000000000IN'));
  }
});
U('Bad input stays harmless: code in phone, WhatsApp, coupon and tracking is shown as text',async p=>{
  const x='<img src=x onerror=1>';const b=await bill(p,{custPhone:x,custWhatsapp:x+'2',tracking:x,cpnCode:'<i>1</i>',cpnAmt:5});
  assert.ok(!/<img src="?x|<i>/.test(b.html));
});

// ── v15.56.0: CGST and SGST in whole paise ──
U('Half paise: every rupee figure has two decimals; CGST equals SGST and is the same on both layouts',async p=>{
  const r=await p.evaluate(base=>{const out=[];const get=(o)=>{const d=document.createElement('div');d.innerHTML=buildInvoiceHTML(Object.assign({},base,o));return d;};
    for(let k=0;k<300;k++){const price=1+k*7.01,ship=k%3?0:50+k*0.37,o={shipping:ship,discount:0,qrAdj:0,grandTotal:Math.round((price+ship)*100)/100,itemsArr:[Object.assign({},base.itemsArr[0],{qty:1,unitPrice:Math.round(price*100)/100})]};
      const F=get(Object.assign({custGstin:'03AAAAA0000A1Z5'},o)),D=get(o),S=D.textContent;
      const three=[...F.querySelectorAll('td,div'),...D.querySelectorAll('td,div')].some(e=>!e.querySelector('td')&&/₹[\d,]+\.\d{3}/.test(e.textContent)); // cell by cell: joined cells run together
      const tax=[...F.querySelectorAll('table')[1].rows].slice(1).map(x=>x.cells[4].textContent);
      const line=[...S.matchAll(/[CS]GST [\d.]+% (₹[\d,.]+)/g)].map(m=>m[1]);
      if(three||tax.join()!==line.join()||tax[0]!==tax[1])out.push([price,tax,line]);}
    return out;},INV());
  assert.deepEqual(r,[]);
});
U('Half paise: ₹83.81 of tax shows as ₹41.91 each, IGST stays ₹83.81',async p=>{
  const a=(await bill(p,{custGstin:'03AAAAA0000A1Z5'})).text;assert.ok(a.includes('2.5%₹41.91')&&!a.includes('41.905')&&a.includes('9%₹7.63'),a);
  const b=(await bill(p,{custGstin:'07AAAAA0000A1Z5',custState:'Delhi',isIntra:false})).text;assert.ok(b.includes('5%₹83.81'),b);
});
U('Half paise: the summary on the New Invoice page too',async p=>{
  const r=await p.evaluate(()=>[vcHalfTax(83.81),vcHalfTax(2.01),vcHalfTax(0.01),vcHalfTax(0),vcHalfTax(100),vcHalfTax('x')]);
  assert.deepEqual(r,[41.91,1.01,0.01,0,50,0]);
  const t=await p.evaluate(()=>{showPage('invoice',document.getElementById('bnav-invoice'));vcFormMode('walk');items=[{id:1,prodNo:'',desc:'Test',hsn:'511211',qty:1,unitPrice:1759.98,discType:'rs',discVal:''}];itemId=1;renderItems();document.getElementById('c-state').value='Punjab';recalc();return document.getElementById('summary-box').textContent;});
  assert.ok(!/\.\d{3}/.test(t),t);
});

(async()=>{let f=0;for(const t of tests){try{await t.f();console.log('✅',t.n);}catch(e){f++;console.log('❌',t.n,'\n   ',(e.message||'').slice(0,700));}}console.log(`\n${tests.length-f}/${tests.length} passed`);process.exit(f?1:0);})();
