// v14.97.0: simpler customer bill (GST compliant), slip fits one page like the bill, split-QR part received shown.
const {makeBackend,openApp,waitIdle}=require('./harness');
const assert=require('assert');
const S0={address:'Shop 12, Main Bazaar, Amritsar, Punjab 143001',phone:'9999999999',bizName:'T',upiId:'x@upi',upiName:'T',gstin:'03ABCDE1234F1Z5',gstEnabled:true};
const tests=[];const T=(n,f)=>tests.push({n,f});
async function start(extra){
  const be=makeBackend();const page=await openApp(be,Object.assign({vc_s:S0},extra||{}));
  await page.waitForTimeout(1500);await waitIdle(page,60000);
  await page.evaluate(()=>{window.print=()=>{};window.open=()=>null;});
  return {page,be};
}
const U=(n,f,extra)=>T(n,async()=>{const {page}=await start(extra);try{await f(page);assert.deepEqual(page.errors,[]);}finally{await page.close2();}});
const items5=[1,2,3,4,5].map(n=>({id:n,prodNo:String(100+n),desc:'Unstitched Suit',hsn:'540754',qty:1,unitPrice:1000+n*100,discType:'rs',discVal:''}));
const INV=(o)=>Object.assign({id:'I1',invNo:'VC/2026-27/001',invDate:'2026-12-20',fy:'2026-27',isGST:true,custName:'Test Customer',custPhone:'9876543210',custState:'Punjab',isIntra:true,dispatchMethod:'walkin',shipping:0,discount:0,grandTotal:6500,itemsArr:items5,gstin:'03ABCDE1234F1Z5'},o||{});
const bill=(p,o)=>p.evaluate(i=>{const d=document.createElement('div');d.innerHTML=buildInvoiceHTML(i);return{html:d.innerHTML,text:d.textContent.replace(/\s+/g,' ')};},INV(o));
const ths=h=>[...h.matchAll(/<th[^>]*>([^<]*)<\/th>/g)].map(m=>m[1].trim());

// ── simple bill (customer without GSTIN) ──
U('Simple bill: table is #, Description, Qty, Price, Amount (no HSN, no Taxable column)',async p=>{
  const b=await bill(p);const h=ths(b.html);
  assert.ok(!h.includes('HSN'),h.join('|'));assert.ok(!h.includes('Taxable'),h.join('|'));
  assert.ok(h.includes('Qty')&&h.includes('Amount'),h.join('|'));
});
U('Simple bill keeps every value GST Rule 46 needs',async p=>{
  const t=(await bill(p)).text;
  ['TAX INVOICE','03ABCDE1234F1Z5','VC/2026-27/001','20-12-2026','Test Customer','Unstitched Suit','₹6,500.00',
   'Taxable value ₹6,190.48','CGST 2.5% ₹154.76','SGST 2.5% ₹154.76','HSN 540754','Place of supply: Punjab (03)','Reverse charge: No','Prices include GST']
   .forEach(s=>assert.ok(t.toUpperCase().includes(s.toUpperCase()),'missing '+s+'\n'+t));
});
U('Simple bill: no GST Summary table, no Intra-State badge, no FY line',async p=>{
  const t=(await bill(p)).text;
  assert.ok(!/GST Summary/i.test(t));assert.ok(!/Intra-State/.test(t));assert.ok(!/FY:/.test(t));
});
U('Simple bill: big Total box',async p=>{
  const r=await p.evaluate(i=>{const d=document.createElement('div');d.innerHTML=buildInvoiceHTML(i);document.body.appendChild(d);const e=d.querySelector('[data-bill-total]');const out=e?{t:e.textContent,fs:parseFloat(getComputedStyle(e.querySelector('[data-bill-total-amt]')).fontSize)}:null;d.remove();return out;},INV());
  assert.ok(r,'total box');assert.ok(/₹6,500\.00/.test(r.t));assert.ok(r.fs>=18,'font '+r.fs);
});
U('Inter-state simple bill shows IGST 5%',async p=>{
  const t=(await bill(p,{custState:'Delhi',isIntra:false})).text;
  assert.ok(t.includes('IGST 5% ₹309.52'),t);assert.ok(!t.includes('CGST'));assert.ok(t.includes('Place of supply: Delhi (07)'));
});
U('isIntra "false" string from the sheet still gives IGST',async p=>{
  const t=(await bill(p,{custState:'Haryana',isIntra:'false'})).text;assert.ok(t.includes('IGST'));
});
U('Shipping: own taxable and 18% tax in the tax line',async p=>{
  const t=(await bill(p,{shipping:118,grandTotal:6618})).text;
  assert.ok(t.includes('Shipping (SAC 9965) taxable ₹100.00'),t);assert.ok(t.includes('CGST 9% ₹9.00'));assert.ok(t.includes('Taxable value ₹6,190.48'));
});
U('Taxable + taxes add up to the total',async p=>{
  const t=(await bill(p,{shipping:118,grandTotal:6618,discount:0})).text;
  const n=s=>parseFloat(s.replace(/,/g,''));
  const tx=n(t.match(/Taxable value ₹([\d,.]+)/)[1])+n(t.match(/taxable ₹([\d,.]+)/)[1]);
  const taxes=[...t.matchAll(/[CS]GST [\d.]+% ₹([\d,.]+)/g)].reduce((s,m)=>s+n(m[1]),0);
  assert.equal(Math.round((tx+taxes)*100),661800);
});
U('Discounts still shown (per suit and overall)',async p=>{
  const it=items5.map((x,i)=>i===0?Object.assign({},x,{discType:'rs',discVal:'100'}):x);
  const b=await bill(p,{itemsArr:it,discount:300,grandTotal:6200});
  assert.ok(ths(b.html).some(h=>/Disc/.test(h)));assert.ok(/Overall discount/.test(b.text),b.text);
});
U('Business customer with GSTIN keeps the full layout',async p=>{
  const b=await bill(p,{custGstin:'03AAAAA0000A1Z5'});
  assert.ok(ths(b.html).includes('HSN'));assert.ok(/GST Summary/.test(b.text));assert.ok(/Buyer GSTIN/.test(b.text));
});
U('Bill of Supply (GST off) has no tax line',async p=>{
  const t=(await bill(p,{isGST:false})).text;assert.ok(/BILL OF SUPPLY/i.test(t));assert.ok(!/CGST|Taxable value/.test(t));
});
U('All three copies use the new layout with their copy label',async p=>{
  const r=await p.evaluate(i=>['ORIGINAL FOR RECIPIENT','DUPLICATE FOR TRANSPORTER','TRIPLICATE FOR SUPPLIER'].map(l=>{const h=getInvHtml(i,l);return h.includes(l)&&h.includes('Reverse charge: No')&&!/>HSN</.test(h);}),INV());
  assert.deepEqual(r,[true,true,true]);
});
U('Items lost from an oversized invoice: tax line still from the stored total',async p=>{
  const t=(await bill(p,{itemsArr:[]})).text;assert.ok(t.includes('Taxable value ₹6,190.48'),t);
});
U('Paid by UPI line still printed',async p=>{
  const t=(await bill(p,{payRefs:'633912345678'})).text;assert.ok(t.includes('Paid by UPI, Ref 633912345678'));
});
U('HTML in customer name, coupon code and description is escaped',async p=>{
  const it=[Object.assign({},items5[0],{desc:'<img src=x onerror=1>'})];
  const b=await bill(p,{custName:'<script>x</script>',cpnCode:'<b>X</b>',cpnAmt:10,discount:10,itemsArr:it,grandTotal:1090});
  assert.ok(!/<script>|<img src="x"|<b>X<\/b>/.test(b.html));
});
U('No folded-hands emoji',async p=>{assert.ok(!(await bill(p)).html.includes('🙏'));});

// ── slip ──
async function slipSetup(p,n){
  await p.evaluate(n=>{showPage('invoice',document.getElementById('bnav-invoice'));vcFormMode('walk');
    items=Array.from({length:n},(_,k)=>({id:k+1,prodNo:String(100+k),desc:'Unstitched Suit',hsn:'540754',qty:1,unitPrice:1000+k*100,discType:'rs',discVal:''}));itemId=n;renderItems();
    document.getElementById('c-name').value='Test Customer';document.getElementById('c-phone').value='9876543210';document.getElementById('c-state').value='Punjab';recalc();
    document.getElementById('dispatch-method').value='walkin';},n);
}
async function pagesOf(p){await p.emulateMedia({media:'print'});const b=await p.pdf({format:'A4'});await p.emulateMedia({media:'screen'});return (b.toString('latin1').match(/\/Type\s*\/Page[^s]/g)||[]).length;}
const LOGO='data:image/png;base64,'+require('zlib')&&'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
U('Slip: QR sits beside the total, "Tax invoice to follow" kept, same simple layout',async p=>{
  await slipSetup(p,5);
  const r=await p.evaluate(()=>{vcMakeOrderSlip();const a=document.getElementById('print-area');const tb=a.querySelector('[data-bill-total]');
    return{qrIn:!!(tb&&tb.parentElement.querySelector('img[data-slip-qr]')),t:a.textContent,h:a.innerHTML};});
  assert.ok(r.qrIn,'QR next to total');assert.ok(/Tax invoice to follow/.test(r.t));assert.ok(!/>HSN</.test(r.h));assert.ok(/ORDER SLIP/i.test(r.t));
});
for(const n of [5,8]){
  U('Slip with '+n+' suits and a logo prints on one page, like the bill',async p=>{
    await p.evaluate(l=>{logoB64=l;},'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==');
    await slipSetup(p,n);
    await p.evaluate(()=>vcMakeOrderSlip());await p.waitForTimeout(300);
    const slip=await pagesOf(p);
    await p.evaluate(()=>{const it=items;document.getElementById('print-area').innerHTML='<div class="print-page">'+buildInvoiceHTML({invNo:'VC/2026-27/001',invDate:today(),fy:'2026-27',isGST:true,custName:'Test Customer',custPhone:'9876543210',custState:'Punjab',dispatchMethod:'walkin',grandTotal:calcTotals(it,0,0).grandIncl,itemsArr:it,logoB64,payRefs:'633912345678'})+'</div>';});
    const bl=await pagesOf(p);
    assert.equal(slip,1,'slip pages');assert.equal(bl,1,'bill pages');
  });
}
U('Slip height is close to the bill height (within 15%)',async p=>{
  await slipSetup(p,5);
  const r=await p.evaluate(()=>{vcMakeOrderSlip();const a=document.getElementById('print-area');a.style.cssText='display:block;position:absolute;left:0;top:0;width:794px;';
    const s=a.firstElementChild.scrollHeight;
    a.innerHTML='<div class="print-page">'+buildInvoiceHTML({invNo:'X',invDate:today(),fy:'2026-27',isGST:true,custName:'Test Customer',custState:'Punjab',dispatchMethod:'walkin',grandTotal:6500,itemsArr:items,payRefs:'633912345678'})+'</div>';
    const b=a.firstElementChild.scrollHeight;a.removeAttribute('style');return{s,b};});
  assert.ok(r.s<=r.b*1.15,JSON.stringify(r));
});
U('Bill preview: no sideways scroll on a phone (390px)',async p=>{
  const r=await p.evaluate(i=>{showPage('invoice',document.getElementById('bnav-invoice'));const ph=document.getElementById('inv-preview-html');ph.innerHTML=getInvHtml(i);document.getElementById('inv-preview-section').style.display='block';return document.documentElement.scrollWidth<=innerWidth+1;},INV());
  assert.ok(r);
});

// ── split QR: part received ──
U('payPartNews: first look is silent, then a new part gives one message',async p=>{
  const r=await p.evaluate(()=>{
    const w=[{id:'C1',price:3000,parts:'1500|1500',_got:1,_of:2,_pays:[{amount:1500}],phone:'+91 98765 43210'}];
    const a=payPartNews(w,null);               // no record yet: remember quietly
    const b=payPartNews(w,a.seen);             // nothing new
    const c=payPartNews([{id:'C1',price:3000,parts:'1000|1000|1000',_got:2,_of:3,_pays:[{amount:1000},{amount:1000}]}],{C1:1});
    const d=payPartNews([{id:'C2',price:3000,parts:'1500|1500',_got:1,_of:2,_pays:[{amount:1500}]}],{C1:1}); // new sale, one part in
    const e=payPartNews([],{C1:1});            // paid in full or gone: forgotten
    return{a:a.news.length,b:b.news.length,c:c.news.map(x=>x.text),d:d.news.length,e:e.seen};
  });
  assert.equal(r.a,0);assert.equal(r.b,0);assert.equal(r.d,1);assert.deepEqual(r.e,{});
  assert.deepEqual(r.c,['💳 Part 2 of 3 received: ₹2,000.00 of ₹3,000.00 in. Waiting for ₹1,000.00.']);
});
U('payPartProgress: amounts in, out of and left',async p=>{
  const r=await p.evaluate(()=>[payPartProgress({price:2500,_pays:[{amount:1250}]}),payPartProgress({price:2500,_pays:[]}),payPartProgress({price:'x',_pays:[{amount:'y'}]})]);
  assert.deepEqual(r[0],{got:1250,of:2500,left:1250});assert.deepEqual(r[1],{got:0,of:2500,left:2500});assert.deepEqual(r[2],{got:0,of:0,left:0});
});
const ALERT_T=()=>new Date(Date.now()-60000).toISOString();
U('Part arrives: pop-up, waiting row and Home card show it',async p=>{
  const r=await p.evaluate(at=>{
    const c={id:'CS1',price:3000,amount:3000,parts:'1700|1300',createdAt:new Date(Date.now()-3600e3).toISOString(),status:'open',phone:'+91 98765 43210'};
    vcxStore('payc',c);vcPayRefresh();
    const msgs=[];const ot=window.toast;window.toast=(m)=>{msgs.push(m);};
    bankAlerts.push({id:'633900000011',utr:'633900000011',amount:1700,txnAt:at,src:'sms'});
    vcPayAutoMatch();vcPayRefresh();
    window.toast=ot;
    try{showSubPage('payments');}catch(e){}vcPayRender();
    const home=document.getElementById('vc-pay-card').textContent,pay=(document.getElementById('vc-pay-body')||document.body).textContent;
    return{msgs,home,pay};
  },ALERT_T());
  assert.ok(r.msgs.some(m=>m.includes('Part 1 of 2 received: ₹1,700.00 of ₹3,000.00 in. Waiting for ₹1,300.00.')),r.msgs.join('\n'));
  assert.ok(/Part paid \(1\)/.test(r.home),r.home);assert.ok(r.home.includes('₹1,700.00 of ₹3,000.00 received'),r.home);
  assert.ok(r.pay.includes('₹1,700.00 of ₹3,000.00 received'));
});
U('Same part seen again (reload or second phone sync): no second pop-up',async p=>{
  const r=await p.evaluate(at=>{
    vcxStore('payc',{id:'CS2',price:3000,amount:3000,parts:'1700|1300',createdAt:new Date(Date.now()-3600e3).toISOString(),status:'open'});vcPayRefresh();
    bankAlerts.push({id:'633900000012',utr:'633900000012',amount:1700,txnAt:at,src:'sms'});
    const msgs=[];const ot=window.toast;window.toast=m=>msgs.push(m);
    vcPayAutoMatch();vcPayRefresh();vcPayRefresh();vcPayRefresh();window.toast=ot;return msgs.filter(m=>/Part 1 of 2/.test(m)).length;
  },ALERT_T());
  assert.equal(r,1);
});
U('Home card has no Part paid box when nothing is part paid',async p=>{
  const r=await p.evaluate(()=>{vcPayRefresh();return document.getElementById('vc-pay-card').textContent;});
  assert.ok(!/Part paid/.test(r));
});

(async()=>{let f=0;for(const t of tests){try{await t.f();console.log('✅',t.n);}catch(e){f++;console.log('❌',t.n,'\n   ',(e.message||'').slice(0,400));}}console.log(`\n${tests.length-f}/${tests.length} passed`);process.exit(f?1:0);})();
