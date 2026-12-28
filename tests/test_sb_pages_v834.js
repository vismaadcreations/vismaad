// v15.34.0 Sales Book: "I already printed the new pages", and the question after a print stays until it is answered.
const {makeBackend,openApp,waitIdle}=require('./harness');const assert=require('assert');
const FY='2026-27',T0='2026-12-01T00:00:00.000Z';
// 8 bills on 6 dates: whole book in the new layout = 6 pages. The old book has bills 1 to 5 on 2 pages.
const DAYS=['2026-11-01','2026-11-01','2026-11-02','2026-11-03','2026-11-03','2026-11-04','2026-11-05','2026-11-06'];
const INV=()=>DAYS.map((d,i)=>({id:'t'+(i+1),invNo:'INV/'+FY+'/00'+(i+1),invDate:d,fy:FY,isGST:true,grandTotal:1050,suitsTotal:1050,shipping:0,discount:0,invoiceStatus:'Active',custName:'Cust '+(i+1),custState:'Punjab',
  dispatchMethod:'hand',itemsArr:[{prodNo:'',desc:'Suit',hsn:'540754',qty:1,unitPrice:1050,costPrice:600}],updatedAt:T0,invUpdatedAt:T0}));
const OLD=n=>INV().slice(0,n===undefined?5:n).map((v,i)=>({id:'INV:'+v.id,key:'INV:'+v.id,type:'Invoice',rank:0,date:v.invDate,fy:FY,vol:1,page:i<3?1:2,serial:i+1,docNo:v.invNo,cust:v.custName,pos:'Punjab (03)',items:'Suit',qty:1,
  tax5:1000,tax18:0,cgst:25,sgst:25,igst:0,total:1050,remarks:'',printedAt:T0,batch:'old',updatedAt:T0}));
const tests=[];
const run=(n,f,o)=>tests.push({n,f:async()=>{
  o=o||{};const be=makeBackend();be.sheets.Invoices=INV();be.sheets.SalesBook=OLD(o.old);be.sheets.Settings[0].legalName='Test Name';
  const p=await openApp(be,{vc_inv:INV(),vc_s:{address:'A',phone:'9999999999',legalName:'Test Name',gstin:'03ABCDE1234F1Z5',gstEnabled:true,gstStartDate:'2026-11-01'}});if(o.vp)await p.setViewportSize(o.vp);
  await ready(p);await p.evaluate(()=>showSubPage('salesbook'));await p.waitForTimeout(300);
  try{await f(p,be);assert.deepEqual(p.errors,[]);}finally{await p.close2();}
}});
async function ready(p){await p.waitForTimeout(1500);await waitIdle(p,60000);await p.waitForTimeout(700);await p.evaluate(()=>{window._prints=[];const _t=window.toast;window._toasts=[];window.toast=function(m){_toasts.push(String(m));return _t.apply(this,arguments);};window.print=()=>window._prints.push((document.getElementById('vc-pdoc')||{}).innerText||'');});}
const reload=async p=>{await p.reload();await ready(p);await p.evaluate(()=>showSubPage('salesbook'));await p.waitForTimeout(300);};
const sb=p=>p.evaluate(()=>document.getElementById('vc-sb').innerText);
const next=p=>p.evaluate(()=>sbPaginate(sbPending(vcSbEntries(),sbRows),sbRows,_vcFirstFy()).map(x=>[x.page,x.date,x.rows[0].docNo,x.rows[0].serial]));
const toastTxt=p=>p.evaluate(()=>_toasts.join('\n')) // all messages: another one may follow at once;
const pagesIn=be=>Object.fromEntries((be.sheets.SalesBook||[]).map(r=>[r.id,r.page]));
const openAl=async(p,n)=>{await p.click('#vc-sb-already');if(n!==undefined)await p.fill('#vc-sb-al-page',String(n));};
const prev=p=>p.innerText('#vc-sb-al-info');
const settle=async p=>{await p.waitForFunction(()=>!document.querySelector('#loading-overlay.show'),null,{timeout:20000});await p.waitForTimeout(400);};

run('already printed: shows the page\'s date, last bill and next page, then saves pages 1 to N',async(p,be)=>{
  assert.equal((await next(p))[0][0],3); // the bug: carries on from the old pages
  await openAl(p,4);const t=await prev(p);
  assert.match(t,/04-11-2026/);assert.match(t,/INV\/2026-27\/006/);assert.match(t,/page 5/i);assert.match(t,/INV\/2026-27\/007/);
  await p.click('#vc-sb-al-save');await settle(p);
  assert.deepEqual(await next(p),[[5,'2026-11-05','INV/2026-27/007',7],[6,'2026-11-06','INV/2026-27/008',8]]);
  assert.deepEqual(pagesIn(be),{'INV:t1':1,'INV:t2':1,'INV:t3':2,'INV:t4':3,'INV:t5':3,'INV:t6':4});
  assert.equal(be.sheets.SalesBookV1.length,5);assert.equal(be.sheets.SalesBookV1.find(r=>r.id==='V1:INV:t4').page,2);
  assert.equal(await p.locator('#vc-sb-already').count(),0);
  await reload(p);assert.equal((await next(p))[0][0],5);
  assert.equal(await p.evaluate(()=>_prints.length),0);
});
run('after saving, the next normal print starts at the right page with the right totals',async(p,be)=>{
  await openAl(p,4);await p.click('#vc-sb-al-save');await settle(p);
  await p.click('#vc-sb-prepare');await settle(p);await p.click('#vc-sb-print');await p.waitForTimeout(200);
  const t=await p.evaluate(()=>_prints[0]);assert.match(t,/Page 5/);assert.match(t,/Page 6/);assert.doesNotMatch(t,/Page 3\b/);assert.match(t,/6,300\.00/); // brought forward 6 bills
  await p.click('#vc-sb-yes');await settle(p);assert.equal(pagesIn(be)['INV:t8'],6);
});
run('wrong page numbers are refused: empty, 0, minus, decimal, too high, before the last old bill',async(p,be)=>{
  await openAl(p);
  for(const v of ['','0','-3','2.5','7','99999999','2']){await p.fill('#vc-sb-al-page',v);assert.ok(await p.isDisabled('#vc-sb-al-save'),'save off for '+v);}
  assert.match(await prev(p),/page 3/i); // the lowest page that covers the old book
  await p.evaluate(()=>vcSbAlreadySave());await p.waitForTimeout(300);
  assert.equal(be.sheets.SalesBookV1,undefined);assert.equal((await next(p))[0][0],3);
});
run('already printed: no internet for the copy of the old records changes nothing',async(p,be)=>{
  await openAl(p,4);be.opts.failIds=new Set(OLD().map(r=>'V1:'+r.id));
  await p.click('#vc-sb-al-save');await settle(p);
  assert.deepEqual(pagesIn(be),Object.fromEntries(OLD().map(r=>[r.id,r.page])));assert.equal((await next(p))[0][0],3);
  assert.equal(await p.locator('#vc-sb-already').count(),1);
});
run('already printed: pages added on another device meanwhile are not lost',async(p,be)=>{
  await openAl(p,3);be.sheets.SalesBook.push(Object.assign(OLD(6)[5],{page:3,updatedAt:'2026-12-02T00:00:00.000Z'}));
  await p.click('#vc-sb-al-save');await settle(p);
  assert.equal(be.sheets.SalesBookV1,undefined);assert.equal(pagesIn(be)['INV:t6'],3);assert.match(await toastTxt(p),/INV\/2026-27\/006/);
});
run('whole book: the question survives closing the app, and Yes saves what was printed',async(p,be)=>{
  await p.evaluate(()=>vcSbRelayoutStart());assert.match(await sb(p),/Did all 6 page/);
  await reload(p);assert.match(await sb(p),/Did all 6 page/);
  await p.evaluate(()=>showPage('dashboard'));await p.evaluate(()=>showSubPage('salesbook'));assert.match(await sb(p),/Did all 6 page/);
  await p.evaluate(()=>vcSbRelayoutConfirm(true));await settle(p);
  assert.equal(pagesIn(be)['INV:t8'],6);assert.equal(be.sheets.SalesBookV1.length,5);assert.deepEqual(await next(p),[]);
  await reload(p);assert.doesNotMatch(await sb(p),/Did all/);
});
run('whole book: a bill made after the print is not in the printed pages and comes next',async(p,be)=>{
  await p.evaluate(()=>vcSbRelayoutStart());
  await p.evaluate(()=>{const n=JSON.parse(JSON.stringify(invoices.find(i=>i.id==='t8')));n.id='t9';n.invNo='INV/2026-27/009';n.invDate='2026-11-07';invoices.push(n);});
  await p.evaluate(()=>vcSbRelayoutConfirm(true));await settle(p);
  assert.deepEqual(await next(p),[[7,'2026-11-07','INV/2026-27/009',9]]);
});
// the Print page as drawn (v15.61.0; it was a box on Home)
const printPage=p=>p.evaluate(()=>{const d=document.createElement('div');d.id='vc-ap-page';document.body.append(d);vcApRender();const h=d.innerHTML;d.remove();return h;});
run('while the question is open, Sales Book cannot be printed with old numbers (page and Home)',async(p)=>{
  await p.evaluate(()=>{vcSbRelayoutStart();_prints.length=0;});
  assert.equal(await p.locator('#vc-sb-prepare,#vc-sb-print,#vc-sb-already').count(),0);
  assert.doesNotMatch(await printPage(p),/vcApPrint\('sb'\)/);assert.match(await printPage(p),/salesbook/);
  await p.evaluate(()=>{vcApPrint('sb');vcApPrint('all');vcSbPrint();vcSbRelayoutStart();});assert.equal(await p.evaluate(()=>_prints.length),0);
  await p.evaluate(()=>vcSbRelayoutConfirm(false));assert.equal(await p.locator('#vc-sb-prepare').count(),1);assert.equal((await next(p))[0][0],3);
  assert.match(await printPage(p),/vcApPrint\('sb'\)/);
});
run('whole book: Yes without internet keeps the question and changes nothing',async(p,be)=>{
  await p.evaluate(()=>vcSbRelayoutStart());be.opts.failIds=new Set(OLD().map(r=>'V1:'+r.id));
  await p.evaluate(()=>vcSbRelayoutConfirm(true));await settle(p);
  assert.match(await sb(p),/Did all 6 page/);assert.equal(pagesIn(be)['INV:t4'],2);
  be.opts.failIds=null;await p.evaluate(()=>vcSbRelayoutConfirm(true));await settle(p);assert.equal(pagesIn(be)['INV:t4'],3);
});
run('normal print: the question survives closing the app; Yes adds the pages once',async(p,be)=>{
  await p.click('#vc-sb-prepare');await settle(p);await p.click('#vc-sb-print');await p.waitForTimeout(200);
  await reload(p);assert.match(await sb(p),/Did all 3 page/);
  await p.evaluate(()=>{vcSbConfirm(true);vcSbConfirm(true);});await settle(p);
  assert.equal(pagesIn(be)['INV:t6'],3);assert.equal(be.sheets.SalesBook.length,8);assert.doesNotMatch(await sb(p),/Did all/);
});
run('normal print: page numbers used by another device meanwhile are not used twice',async(p,be)=>{
  await p.click('#vc-sb-prepare');await settle(p);await p.click('#vc-sb-print');await p.waitForTimeout(200);
  be.sheets.SalesBook.push(Object.assign(OLD(1)[0],{id:'LOG:z',key:'LOG:z',type:'Note',page:3,serial:6,total:0,tax5:0,updatedAt:'2026-12-02T00:00:00.000Z'}));
  await p.click('#vc-sb-yes');await settle(p);assert.equal(pagesIn(be)['INV:t6'],undefined);assert.match(await toastTxt(p),/another device/i);
});
run('normal print: No leaves the book as it was',async(p,be)=>{
  await p.click('#vc-sb-prepare');await settle(p);await p.click('#vc-sb-print');await p.waitForTimeout(200);await p.click('#vc-sb-no');
  await reload(p);assert.doesNotMatch(await sb(p),/Did all/);assert.equal(be.sheets.SalesBook.length,5);
});
run('a damaged saved question is ignored, and text in it cannot run',async(p)=>{
  for(const v of ['x',{kind:'whole'},{kind:'whole',pages:[]},{kind:'whole',pages:[null]},{kind:'<img src=x onerror=window._x=1>',pages:[{rows:[]}]},{kind:'whole',pages:[{fy:FY,page:'<b>1',rows:[{}]}]}]){
    await p.evaluate(v=>localStorage.setItem('vc_sb_ask',JSON.stringify(v)),v);await reload(p);
    assert.doesNotMatch(await sb(p),/Did all/,JSON.stringify(v));}
  assert.equal(await p.evaluate(()=>window._x),undefined);
});
run('no old book: the already-printed button is not shown',async p=>{assert.equal(await p.locator('#vc-sb-already').count(),0);},{old:0});
for(const [n,vp] of [['phone',{width:375,height:740}],['computer',{width:1280,height:800}]])
run('fits the screen on '+n,async p=>{
  await openAl(p,4);const r=await p.evaluate(()=>{const b=document.querySelector('#vc-sb-al-modal .modal').getBoundingClientRect();return{l:b.left,r:b.right,w:innerWidth,s:document.documentElement.scrollWidth};});
  assert.ok(r.l>=0&&r.r<=r.w&&r.s<=r.w,JSON.stringify(r));
  if(process.env.SHOT)await p.screenshot({path:process.env.SHOT+'-'+n+'.png'});
},{vp});
(async()=>{let bad=0;for(const t of tests){if(process.env.ONLY&&!t.n.includes(process.env.ONLY))continue;try{await t.f();console.log('PASS',t.n);}catch(e){bad++;console.log('FAIL',t.n,'\n   ',String(e.stack||e).split('\n').slice(0,6).join('\n    '));}}
console.log(((process.env.ONLY?tests.filter(t=>t.n.includes(process.env.ONLY)).length:tests.length)-bad)+'/'+tests.length+' passed');process.exit(bad?1:0);})();
