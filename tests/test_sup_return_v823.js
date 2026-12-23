// Return to supplier from Inventory. Unit, integration (real browser, fake sheet), phone and computer sizes, security. Made-up data only.
const {makeBackend,openApp,waitIdle}=require('./harness');
const assert=require('assert');
const NOW=Date.now(),iso=d=>new Date(NOW-d*864e5).toISOString(),SHOT=process.env.SHOT;
const prod=(o={})=>({prodNo:5,name:'Test Suit',qty:5,qtyOriginal:8,qtySold:3,cost:800,sellPrice:1500,dateAdded:'2026-11-01',variants:[],linkedProducts:[],linkedInvoices:[],billNo:'77',billSupplier:'sup one',updatedAt:iso(9),...o});
const COL=()=>prod({prodNo:6,name:'Colour Suit',qty:5,qtyOriginal:5,qtySold:0,variants:[{id:'v1',label:'Red',qty:2,photos:[]},{id:'v2',label:'Blue',qty:3,photos:[]},{id:'v3',label:'Green',qty:0,photos:[]}]});
const seed=(stk,x={})=>({vc_stk:stk||[prod(),COL()],vc_sup:[{id:'s1',name:'Sup One',openingOwed:10000,updatedAt:iso(9)},{id:'s2',name:'Sup Two',updatedAt:iso(9)}],vc_last_sync_time:NOW-36e5,...x});
async function start(s=seed(),be=makeBackend(),size){
  const p=await openApp(be,s);p.be=be;if(size)await p.setViewportSize(size);await p.waitForTimeout(1200);await waitIdle(p,60000);
  await p.evaluate(()=>{checkReviewPopup=()=>{};checkFollowupPopup=()=>{};document.querySelectorAll('.modal-bg.open').forEach(x=>x.classList.remove('open'));showPage('inventory',document.getElementById('bnav-inventory'));document.getElementById('inv-status-filter').value='';renderInventory();});return p;
}
const T=[],S=(n,f)=>T.push([n,f]);
const A=(n,s,f,be,size)=>S(n,async()=>{const p=await start(s?s():undefined,be?be():undefined,size);try{await f(p);assert.deepEqual(p.errors,[]);}finally{await p.close2();}});
const stock=(p,n)=>p.evaluate(n=>{const x=inventory.find(y=>y.prodNo===n);return[x.qty,x.qtyOriginal,x.qtySold,(x.variants||[]).map(v=>v.qty)]},n);
const rec=p=>p.evaluate(()=>supplierTxns);
const owe=(p,s='s1')=>p.evaluate(s=>supNetOutstanding(s),s);
const fill=(p,o)=>p.evaluate(o=>{for(const k in o){const e=document.getElementById('rts-'+k);e.value=o[k];e.dispatchEvent(new Event(e.tagName==='SELECT'?'change':'input',{bubbles:true}));}},o);
const isOpen=p=>p.evaluate(()=>document.getElementById('rts-modal').classList.contains('open'));
const row=(p,n)=>p.evaluate(n=>[...document.querySelectorAll('#inv-list .list-row')].find(r=>r.innerText.includes('#'+n)).innerText,n);

A('One step, by real taps: stock and dues go down together, record on the suit and in the sheet',null,async p=>{
  await p.locator('#inv-list .list-row',{hasText:'Test Suit'}).click();
  await p.locator('#inv-list button',{hasText:'Return to supplier'}).click();
  assert.equal(await p.locator('#rts-sup').inputValue(),'s1','supplier picked from the bill, whatever the capitals');
  assert.equal(await p.locator('#rts-value').inputValue(),'800');assert.ok(!await p.locator('#rts-var-box').isVisible());
  await p.locator('#rts-qty').fill('2');assert.equal(await p.locator('#rts-value').inputValue(),'1600');
  const sum=await p.locator('#rts-sum').innerText();assert.match(sum,/5[^\d]+3/);assert.match(sum,/10,000[^\d]+8,400/);
  await p.locator('#rts-reason').selectOption('Defective');await p.locator('#rts-note').fill('small tear');
  if(SHOT)await p.screenshot({path:SHOT+'/form.png'});
  await p.locator('#rts-save').click();await p.waitForTimeout(500);
  assert.deepEqual(await stock(p,5),[3,6,3,[]],'received count drops too, so it is not counted as sold');
  assert.equal(await owe(p),8400);const t=(await rec(p))[0];
  assert.deepEqual([t.type,t.supplierId,t.amount,String(t.prodNo),t.qty,t.stockQty,t.reason,t.note],['return','s1',1600,'5',2,2,'Defective','small tear']);
  assert.equal(String(p.be.sheets.Inventory.find(x=>String(x.prodNo)==='5').qty),'3');assert.equal(p.be.sheets.SupplierTxns.length,1);
  const r=await row(p,5);assert.match(r,/3 of 6 in stock/);assert.match(r,/2 returned/);assert.match(r,/Returned to supplier[\s\S]*Sup One[\s\S]*Defective/);assert.match(r,/1,600/);
  if(SHOT)await p.screenshot({path:SHOT+'/card.png'});
});
A('Still not counted as sold after the app is closed and opened, and on a second device',null,async p=>{
  await p.evaluate(()=>{rtsOpen(5)});await fill(p,{qty:'2'});await p.evaluate(()=>rtsSave());await p.waitForTimeout(500);
  await p.reload();await p.waitForTimeout(1500);await waitIdle(p,60000);assert.deepEqual(await stock(p,5),[3,6,3,[]]);
  const txt=v=>typeof v==='object'?JSON.stringify(v):String(v),be2=makeBackend();
  for(const k of ['Inventory','SupplierTxns'])be2.sheets[k]=p.be.sheets[k].map(r=>Object.fromEntries(Object.entries(r).map(([a,b])=>[a,txt(b)])));
  be2.sheets.SupplierTxns[0].date='Wed Dec 23 2026 00:00:00 GMT+0530 (India Standard Time)';
  const q=await start(seed(),be2);
  try{assert.deepEqual(await stock(q,5),[3,6,3,[]]);assert.equal(await owe(q),8400);await q.evaluate(()=>vcInvToggle(5));assert.match(await row(q,5),/23-12-2026/);
    const id=(await rec(q))[0].id;await q.evaluate(id=>_doDeleteStxn(id),id);assert.deepEqual(await stock(q,5),[5,8,3,[]],'deleting on the other device puts it back');assert.equal(await owe(q),10000);
  }finally{await q.close2();}
});
A('Colours: only colours in stock, must pick one, only that colour goes down',null,async p=>{
  await p.evaluate(()=>rtsOpen(6));const o=await p.locator('#rts-var option').allInnerTexts();assert.equal(o.length,3);assert.ok(!o.join().includes('Green'));
  await p.evaluate(()=>rtsSave());assert.ok(await isOpen(p));assert.equal((await rec(p)).length,0);
  await fill(p,{var:'v1',qty:'3'});await p.evaluate(()=>rtsSave());assert.ok(await isOpen(p),'only 2 red left');
  await fill(p,{qty:'2'});await p.evaluate(()=>rtsSave());await p.waitForTimeout(400);
  assert.deepEqual(await stock(p,6),[3,3,0,[0,3,0]]);const t=(await rec(p))[0];assert.deepEqual([t.variantId,t.variantLabel],['v1','Red']);assert.match(t.prodDesc,/Red/);
});
A('Deleting asks, then puts the same colour and the dues back; Cancel changes nothing',null,async p=>{
  await p.evaluate(()=>rtsOpen(6));await fill(p,{var:'v2',qty:'3'});await p.evaluate(()=>rtsSave());const id=(await rec(p))[0].id;
  await p.evaluate(()=>vcInvToggle(6));await p.locator('.rts-del').click();
  assert.match(await p.locator('#confirm-modal-body').innerText(),/3 pieces.*stock/i);
  await p.locator('#confirm-modal-cancel').click();assert.equal((await rec(p)).length,1);
  await p.locator('.rts-del').click();await p.locator('#confirm-modal-ok').click();await p.waitForTimeout(400);
  assert.deepEqual(await stock(p,6),[5,5,0,[2,3,0]]);assert.equal(await owe(p),10000);assert.deepEqual(p.be.sheets.DeletedIds.map(x=>x.id),['stx:'+id]);
  await p.evaluate(id=>_doDeleteStxn(id),id);assert.deepEqual(await stock(p,6),[5,5,0,[2,3,0]],'never twice');
});
A('Colour deleted since comes back with its name; a reused product number gets nothing',null,async p=>{
  await p.evaluate(()=>rtsOpen(6));await fill(p,{var:'v1',qty:'2'});await p.evaluate(()=>rtsSave());
  await p.evaluate(()=>{_doDeleteVariant(6,'v1');_doDeleteStxn(supplierTxns[0].id)});
  assert.deepEqual(await p.evaluate(()=>{const x=inventory.find(y=>y.prodNo===6);return[x.qty,x.qtyOriginal,x.variants.map(v=>v.label+v.qty)]}),[5,5,['Blue3','Green0','Red2']]);
  await p.evaluate(()=>rtsOpen(5));await p.evaluate(()=>rtsSave());await p.waitForTimeout(20);
  await p.evaluate(()=>{_doDeleteProduct(5);inventory.push({prodNo:5,name:'New lot',qty:4,qtyOriginal:4,qtySold:0,variants:[],updatedAt:new Date().toISOString()});vcInvToggle(5)});
  assert.ok(!/Returned to supplier\n/.test(await row(p,5)));await p.evaluate(()=>_doDeleteStxn(supplierTxns[0].id));assert.deepEqual(await stock(p,5),[4,4,0,[]]);
});
A('Bad entries save nothing',()=>seed([prod(),prod({prodNo:7,name:'No cost',cost:0,billSupplier:''}),prod({prodNo:8,name:'Empty',qty:0,qtyOriginal:3})]),async p=>{
  await p.evaluate(()=>rtsOpen(5));
  for(const o of [{qty:'0'},{qty:'-1'},{qty:'1.5'},{qty:''},{qty:'6'},{qty:'1e9'},{qty:'1',value:'0'},{value:'-5'},{value:''},{value:'800',date:''},{date:'2026-12-01',sup:''},{sup:'__new'}]){await fill(p,o);await p.evaluate(()=>rtsSave());assert.ok(await isOpen(p),JSON.stringify(o));}
  assert.equal((await rec(p)).length,0);assert.deepEqual(await stock(p,5),[5,8,3,[]]);
  await p.evaluate(()=>{closeRts();rtsSave();rtsOpen(8);rtsOpen(99);rtsOpen('x')});assert.ok(!await isOpen(p));assert.equal((await rec(p)).length,0);
  await p.evaluate(()=>rtsOpen(7));assert.equal(await p.locator('#rts-value').inputValue(),'');assert.equal(await p.locator('#rts-sup').inputValue(),'');
  await p.evaluate(()=>{vcInvToggle(8)});assert.ok(!/Return to supplier/.test(await row(p,8)),'nothing in stock, no button');
});
A('Typed value is kept when the quantity changes; double tap saves once; new supplier is added once',null,async p=>{
  await p.evaluate(()=>rtsOpen(5));await fill(p,{value:'700.50'});await fill(p,{qty:'2',sup:'__new',newsup:' Fresh Mill '});assert.equal(await p.locator('#rts-value').inputValue(),'700.50');
  await p.evaluate(()=>{rtsSave();rtsSave()});await p.waitForTimeout(400);const t=await rec(p);assert.equal(t.length,1);assert.equal(t[0].amount,700.5);
  await p.evaluate(()=>rtsOpen(5));await fill(p,{sup:'__new',newsup:'fresh mill'});await p.evaluate(()=>rtsSave());
  assert.deepEqual(await p.evaluate(()=>[suppliers.filter(s=>/fresh/i.test(s.name)).map(s=>s.name),supplierTxns.length]),[['Fresh Mill'],2]);assert.equal(await owe(p,t[0].supplierId),-1500.5);
  assert.ok(p.be.sheets.Suppliers.some(s=>s.name==='Fresh Mill'));
});
A('All returned: says so instead of Sold out; What to buy does not count it as bought or sold',()=>seed([prod({qty:2,qtyOriginal:2,qtySold:0})]),async p=>{
  await p.evaluate(()=>rtsOpen(5));await fill(p,{qty:'2'});await p.evaluate(()=>rtsSave());
  const r=await row(p,5);assert.match(r,/All returned to supplier/);assert.ok(!/Sold out/.test(r));assert.deepEqual(await stock(p,5),[0,0,0,[]]);
  const w=await p.evaluate(()=>JSON.stringify(vcWtbData(invoices,inventory,{months:'all',now:Date.now(),eraStart:''})));assert.ok(!/"bought":[1-9]/.test(w));
});
A('Dated on or before a stock count: asks, and No leaves the counted stock alone',()=>seed([prod({stockCountDate:'2026-12-10'})]),async p=>{
  await p.evaluate(()=>rtsOpen(5));await fill(p,{date:'2026-12-05'});await p.evaluate(()=>rtsSave());await p.waitForTimeout(150);
  assert.match(await p.locator('#confirm-modal-body').innerText(),/stock count/);assert.equal((await rec(p)).length,0);
  await p.locator('#confirm-modal-cancel').click();await p.waitForTimeout(300);
  assert.deepEqual(await stock(p,5),[5,8,3,[]]);assert.equal(await owe(p),9200);const t=(await rec(p))[0];assert.equal(t.stockQty,0);
  await p.evaluate(id=>_doDeleteStxn(id),t.id);assert.deepEqual(await stock(p,5),[5,8,3,[]]);
});
A('Counted after the return: deleting asks if the pieces came back',null,async p=>{
  await p.evaluate(()=>rtsOpen(5));await fill(p,{date:'2026-12-05'});await p.evaluate(()=>rtsSave());
  await p.evaluate(()=>{inventory.find(x=>x.prodNo===5).stockCountDate='2026-12-10';deleteStxn(supplierTxns[0].id)});
  await p.locator('#confirm-modal-ok').click();await p.waitForTimeout(200);assert.match(await p.locator('#confirm-modal-body').innerText(),/come back/);
  await p.locator('#confirm-modal-cancel').click();await p.waitForTimeout(300);assert.deepEqual(await stock(p,5),[4,7,3,[]]);assert.equal((await rec(p)).length,0);
});
A('Suppliers page: old returns work as before, new ones show the reason and that stock went down',()=>seed(null,{vc_stxn:[{id:'o1',supplierId:'s1',type:'return',date:'2026-12-01',amount:500,prodNo:'5',prodDesc:'Old way',qty:1,returnStatus:'pending',note:'',updatedAt:iso(5)}]}),async p=>{
  await p.evaluate(()=>rtsOpen(5));await fill(p,{reason:'Wrong colour or design'});await p.evaluate(()=>rtsSave());
  await p.evaluate(()=>{showSubPage('suppliers');setSupTab('s1','txns')});const t=await p.locator('#sup-page-content').innerText();
  assert.match(t,/Wrong colour or design/);assert.match(t,/1 taken off stock/i);assert.match(t,/Old way/);
  await p.evaluate(()=>setSupTab('s1','ledger'));assert.match(await p.locator('#sup-page-content').innerText(),/Wrong colour or design/);
  await p.evaluate(()=>deleteStxn('o1'));assert.ok(!/stock/i.test(await p.locator('#confirm-modal-body').innerText()));await p.locator('#confirm-modal-ok').click();await p.waitForTimeout(200);
  assert.deepEqual(await stock(p,5),[4,7,3,[]]);
});
A('A suit with a return is never renumbered when a pending one before it is deleted',()=>seed([prod({prodNo:5,qty:1,qtyOriginal:1,qtySold:0,reviewStatus:'pending'}),prod({prodNo:6,qty:2,qtyOriginal:2,qtySold:0,reviewStatus:'pending'})]),async p=>{
  await p.evaluate(()=>{rtsOpen(6);rtsSave()});assert.equal((await rec(p)).length,1);
  assert.match(await p.evaluate(()=>_sbRenumberPlan(5).blocker),/#6 .*return/);
});
A('Sheet not reachable: saved on the phone and sent on the next sync',null,async p=>{
  p.be.opts.failIds=new Set(['5']);await p.evaluate(()=>{rtsOpen(5);rtsSave()});await p.waitForTimeout(600);assert.deepEqual(await stock(p,5),[4,7,3,[]]);
  p.be.opts.failIds=null;await p.evaluate(()=>syncAll(true));await waitIdle(p,60000);assert.equal(String(p.be.sheets.Inventory.find(x=>String(x.prodNo)==='5').qty),'4');assert.equal(p.be.sheets.SupplierTxns.length,1);
});
const X='<img src=x onerror="window.__x=1">\'");window.__x=1;//';
A('Security: names, colours, notes and sheet text never run as code',()=>{const s=seed([prod({name:X,cost:'800<b>',billSupplier:X,variants:[{id:X,label:X,qty:5,photos:[]}]})],{vc_stxn:[{id:X,supplierId:'s1',supplierName:X,type:'return',date:X,amount:X,prodNo:'5',prodDesc:X,variantLabel:X,qty:X,stockQty:X,reason:X,note:X,returnStatus:X,updatedAt:iso(1)}]});s.vc_sup[0].name=X;return s;},async p=>{
  await p.evaluate(()=>vcInvToggle(5));await p.evaluate(()=>rtsOpen(5));await fill(p,{note:X,qty:'1',value:'10'});
  await p.evaluate(()=>{document.getElementById('rts-reason').innerHTML+='<option value="zzz">zzz</option>'});await p.evaluate(()=>rtsSave());
  await p.evaluate(()=>{showSubPage('suppliers');setSupTab('s1','txns')});await p.evaluate(()=>setSupTab('s1','ledger'));
  await p.evaluate(()=>{showPage('inventory',document.getElementById('bnav-inventory'));renderInventory()});await p.waitForTimeout(400);
  assert.equal(await p.evaluate(()=>window.__x),undefined);assert.equal(await p.evaluate(()=>document.querySelectorAll('img[src="x"]').length),0);
  await p.locator('.rts-del').last().click();await p.waitForTimeout(200);assert.equal(await p.evaluate(()=>window.__x),undefined);
});
for(const [n,size] of [['small phone',{width:320,height:568}],['phone',{width:390,height:844}],['computer',{width:1366,height:768}]])
  A('Fits the screen: '+n,null,async p=>{
    await p.evaluate(()=>{rtsOpen(6);rtsSave();const e=document.getElementById('rts-var');e.value='v1';e.dispatchEvent(new Event('change',{bubbles:true}));rtsSave();vcInvToggle(6)});await p.waitForTimeout(400);
    const wide=()=>p.evaluate(()=>[...document.querySelectorAll('.vc-inv-det,.vc-inv-det *')].every(e=>e.getBoundingClientRect().right<=innerWidth));
    assert.ok(await wide());assert.ok((await p.locator('.rts-del').boundingBox()).height>=36);
    if(SHOT)await p.locator('#inv-list .list-row',{hasText:'Colour Suit'}).screenshot({path:SHOT+'/card-'+size.width+'.png'});
    await p.evaluate(()=>rtsOpen(6));await p.waitForTimeout(400);assert.ok(await p.evaluate(()=>{const m=document.querySelector('#rts-modal .modal');return m.scrollWidth<=m.clientWidth+1}));
    if(SHOT)await p.screenshot({path:SHOT+'/form-'+size.width+'.png'});
    await p.locator('#rts-save').scrollIntoViewIfNeeded();const b=await p.locator('#rts-save').boundingBox();assert.ok(b.y+b.height<=size.height&&b.height>=(size.width<768?44:36));
  },null,size);
(async()=>{let bad=0,i=0;const q=T.filter(t=>!process.env.ONLY||t[0].includes(process.env.ONLY));
  await Promise.all([0,1,2].map(async()=>{while(i<q.length){const [n,f]=q[i++];try{await f();console.log('PASS',n);}catch(e){bad++;console.log('FAIL',n,'\n   ',String(e.stack).split('\n').slice(0,14).join(' | ').slice(0,900));}}}));
  console.log(q.length-bad+' passed, '+bad+' failed');process.exit(bad?1:0);})();
