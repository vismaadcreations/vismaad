// v15.35.0 Printed pages are plain white behind the bill (they were cream, so the paper below a short bill looked yellow).
const {makeBackend,openApp,waitIdle}=require('./harness');
const assert=require('assert');
const S0={address:'Shop 12, Main Bazaar, Amritsar',phone:'9999999999',bizName:'T',upiId:'x@upi',upiName:'T',gstin:'03ABCDE1234F1Z5',gstEnabled:true};
const INV=n=>({id:'I'+n,invNo:'VC/2026-27/00'+n,invDate:'2026-12-20',fy:'2026-27',isGST:true,custName:'Test Customer',custPhone:'9876543210',custState:'Punjab',isIntra:true,dispatchMethod:'walkin',shipping:0,discount:0,grandTotal:1050,itemsArr:[{id:1,prodNo:'101',desc:'Unstitched Suit',hsn:'540754',qty:1,unitPrice:1050,discType:'rs',discVal:''}],gstin:'03ABCDE1234F1Z5'});
const tests=[];
function run(n,f){tests.push({n,f:async()=>{
  const page=await openApp(makeBackend(),{vc_s:S0});
  try{await page.waitForTimeout(1500);await waitIdle(page,60000);
    await page.evaluate(()=>{window.print=()=>{};window.open=()=>null;});
    await f(page);assert.deepEqual(page.errors,[]);
  }finally{await page.close2();}
}});}
// Colours of a page picture: [bottom middle, bottom left corner, right edge], read from the real pixels
async function pixels(page,target){
  const png=(await target.screenshot()).toString('base64');
  return page.evaluate(async b=>{const im=new Image();im.src='data:image/png;base64,'+b;await im.decode();
    const c=document.createElement('canvas');c.width=im.width;c.height=im.height;const g=c.getContext('2d');g.drawImage(im,0,0);
    return[[im.width>>1,im.height-4],[3,im.height-4],[im.width-4,im.height>>1]].map(([x,y])=>[...g.getImageData(x,y,1,1).data].slice(0,3).join());},png);
}
const WHITE=['255,255,255','255,255,255','255,255,255'];
const printView=async(p,dark)=>{await p.setViewportSize({width:794,height:1123});await p.emulateMedia({media:'print',colorScheme:dark?'dark':'light'});await p.waitForTimeout(400);};
for(const dark of [false,true])
run('one bill: the paper around and below it is white'+(dark?' (device in dark mode)':''),async p=>{
  await p.evaluate(i=>_bulkPrintRun([i]),INV(1));await printView(p,dark);
  assert.ok(await p.locator('#print-area').getByText('Test Customer').first().isVisible());
  assert.deepEqual(await pixels(p,p),WHITE);
});
run('other prints (Sales Book, lists, labels) are white too',async p=>{
  await p.evaluate(()=>vcPrintInApp('@page{size:A4;margin:8mm;}body{background:#fff;}','<p>Short list</p>'));await printView(p);
  assert.deepEqual(await pixels(p,p),WHITE);
});
run('iPhone: the page Safari prints is white',async p=>{
  const url=await p.evaluate(i=>{document.getElementById('print-area').innerHTML='<div class="print-page">'+buildInvoiceHTML(i)+'</div>';
    return new URL('print.html',location.href).href+'#'+_vcB64u(JSON.stringify(_vcPrintPayload('Bill')));},INV(1));
  const q=await p.context().newPage();
  await q.addInitScript(()=>{window.print=()=>{};});
  await q.route(/^https?:\/\/(?!127\.0\.0\.1|localhost)/,r=>r.abort());
  await q.goto(url);await q.getByText('Test Customer').first().waitFor({timeout:15000});
  await printView(q);
  assert.deepEqual(await pixels(p,q),WHITE);
});
run('the Total box keeps its beige colour',async p=>{
  await p.evaluate(i=>_bulkPrintRun([i]),INV(1));await printView(p);
  assert.equal(await p.evaluate(()=>getComputedStyle(document.querySelector('#print-area [data-bill-total]')).backgroundColor),'rgb(245, 230, 200)');
});
run('the app on screen keeps its own background',async p=>{
  assert.notEqual(await p.evaluate(()=>getComputedStyle(document.body).backgroundImage),'none');
});
(async()=>{let bad=0;for(const t of tests){try{await t.f();console.log('PASS',t.n);}catch(e){bad++;console.log('FAIL',t.n,'\n   ',String(e.stack||e).split('\n').slice(0,14).join('\n    '));}}
console.log((tests.length-bad)+'/'+tests.length+' passed');process.exit(bad?1:0);})();
