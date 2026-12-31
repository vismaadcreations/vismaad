// v15.44.0: Dropship articles: a list with name, cost, selling price and supplier; picked on a bill it marks the suit dropship by itself. Made-up data only.
const {makeBackend,openApp,waitIdle}=require('./harness');const assert=require('assert');
const NOW=Date.now(),T0=new Date(NOW-36e5).toISOString(),D=n=>new Date(NOW-n*864e5).toISOString().slice(0,10);
const PHONE={width:390,height:844},LAPTOP={width:1366,height:768},SMALL={width:320,height:640};
const S1={id:'S1',name:'Amrit Textiles',updatedAt:T0},S2={id:'S2',name:'Bela Fabrics',updatedAt:T0};
const A=(id,n,name,cost,o)=>Object.assign({id,n,name,cost,supId:'S1',createdAt:T0,updatedAt:T0},o||{});
const ARTS=[A('a1',1,'Cotton Phulkari',1450,{price:1950}),A('a2',2,'Velvet Bridal',2600,{supId:'S2'}),A('a3',3,'Cotton Block Print',800)];
const STK=[{prodNo:7,name:'Cotton Lawn',hsn:'520852',fabric:'',sellPrice:1500,cost:900,qty:3,qtyOriginal:3,dateAdded:'2026-11-01',variants:[],updatedAt:T0}];
const SET={address:'Addr 1',phone:'9999999999',bizName:'Test Biz',gstin:'03ABCDE1234F1Z5',gstEnabled:true,gstStartDate:'2026-04-01',upiId:'',updatedAt:T0};
const tests=[];const T=(n,f)=>tests.push({n,f});
async function start(o){
  o=o||{};const sup=o.sup||[S1,S2],arts=o.arts||ARTS,be=makeBackend();
  Object.assign(be.sheets,{Suppliers:sup,Inventory:STK.map(p=>({...p,variants:'[]'})),Settings:[{id:'settings',...SET}],DropArticles:arts.map(x=>Object.fromEntries(Object.entries(x).map(([k,v])=>[k,String(v)])))});
  const page=await openApp(be,{vc_s:SET,vc_sup:sup,vc_stk:STK,vc_ds_articles:o.noLocal?[]:arts,...(o.seed||{})});
  await page.setViewportSize(o.vp||PHONE);await page.waitForTimeout(1200);await waitIdle(page,60000);
  await page.evaluate(()=>{window.vcPayGate=async()=>null;window.vcPdfPrompt=()=>{};});
  return{be,p:page};
}
const run=(n,f,o)=>T(n,async()=>{const x=await start(o);try{await f(x.p,x.be);assert.deepEqual(x.p.errors,[]);}finally{await x.p.close2();}});
const list=async p=>{await p.evaluate(()=>showSubPage('dsart'));await p.click('#inv-add-btn');}; // v15.46.0: a tab of Inventory; the form opens with its Add button
const bill=(p,m)=>p.evaluate(m=>{closeSubPage();showPage('invoice',document.getElementById('bnav-invoice'));vcFormMode(m||'online');},m);
const add=async(p,name,cost,sup,price)=>{await p.fill('#da-name',name);await p.fill('#da-cost',String(cost));await p.fill('#da-price',price==null?'':String(price));if(sup!==undefined)await p.selectOption('#da-sup',sup);await p.click('#da-save');};
const live=p=>p.evaluate(()=>daList().map(x=>[x.n,x.name,x.cost,x.supId]));
const row=(p,n=0)=>p.evaluate(n=>({...items[n]}),n);
const id=(p,n=0)=>p.evaluate(n=>items[n].id,n);
const search=async(p,q,n=0)=>{const i=await id(p,n);if(!await p.locator('#iname-'+i).isVisible())await p.click('#vc-nsbtn-'+i);await p.fill('#iname-'+i,q);return i;};
const pick=async(p,q,a,n=0)=>{const i=await search(p,q,n),b=p.locator('#nsl-'+i+' [data-ns-tab=ds]');if(await b.getAttribute('aria-selected')!=='true')await b.click();await p.click('#nsl-'+i+' [data-da-pick="'+a+'"]');return i;};
const wide=p=>p.evaluate(()=>document.documentElement.scrollWidth<=innerWidth+1);
const text=(p,s)=>p.locator(s).innerText();
async function save(p,o){
  o=o||{};await p.fill('#c-name',o.name||'Asha Test');
  await p.evaluate(o=>{document.getElementById('c-state').value=o.state||'Punjab';updateTaxType();if(!_vcWalk){document.getElementById('dispatch-method').value='indiapost';updateDispatchFields();document.getElementById('shipping').value=o.ship==null?100:o.ship;_shipManual=true;document.getElementById('shipping-cost').value=o.paid==null?60:o.paid;document.getElementById('discount').value=o.disc||0;recalc();}},o);
  const n=await p.evaluate(()=>invoices.length);await p.evaluate(()=>generateInvoice());
  await p.waitForFunction(n=>invoices.length===n+1,n,{timeout:15000});return p.evaluate(()=>JSON.parse(JSON.stringify(invoices[invoices.length-1])));
}

// ── the list ──
for(const [d,vp] of [['phone',PHONE],['laptop',LAPTOP],['small phone',SMALL]])run('list, '+d+': add, change and remove an article',async(p,be)=>{
  await list(p);assert.match(await text(p,'#da-list'),/No articles yet/i);
  await add(p,'  Cotton   Phulkari ','1450.5','S2','1999');assert.equal(await p.evaluate(()=>daList()[0].price),1999);assert.match(await text(p,'#da-list'),/1,999/);
  assert.deepEqual(await live(p),[[1,'Cotton Phulkari',1450.5,'S2']]);assert.match(await text(p,'#da-list'),/Cotton Phulkari[\s\S]*DS-1 · Bela Fabrics/);assert.match(await text(p,'#da-list'),/1,450.5/);
  assert.equal(await p.inputValue('#da-name'),'');
  await add(p,'Velvet Bridal',2600,'S1');assert.equal((await live(p)).length,2);
  await p.click('#da-list [data-da]:has-text("Cotton Phulkari")');assert.equal(await p.inputValue('#da-cost'),'1450.5');
  await p.fill('#da-cost','1500');await p.click('#da-save');assert.deepEqual((await live(p)).find(x=>x[0]===1),[1,'Cotton Phulkari',1500,'S2']);
  await p.waitForFunction(()=>!(_vcxDirty().da||[]).length,null,{timeout:15000});
  assert.equal(be.sheets.DropArticles.length,2);assert.equal(+be.sheets.DropArticles.find(x=>x.name==='Cotton Phulkari').cost,1500);assert.equal(+be.sheets.DropArticles.find(x=>x.name==='Cotton Phulkari').price,1999);
  await p.click('#da-list [data-da]:has-text("Velvet Bridal")');await p.click('#da-del');await p.click('#confirm-modal-ok');
  assert.deepEqual((await live(p)).map(x=>x[1]),['Cotton Phulkari']);assert.ok(await wide(p));
},{arts:[],vp});
run('list: name, cost and supplier are needed, and the same article is not added twice',async p=>{
  await list(p);const n=async()=>(await live(p)).length;
  await add(p,'   ',100,'S1');assert.equal(await n(),3);
  for(const c of ['','0','-5','1e9']){await add(p,'New suit',c,'S1');assert.equal(await n(),3,'cost '+c);}
  await add(p,'New suit',100,'');assert.equal(await n(),3);
  await add(p,'cotton  PHULKARI',100,'S1');assert.equal(await n(),3);
  await add(p,'Cotton Phulkari',100,'S2');assert.equal(await n(),4); // another supplier's suit
});
run('list: the only supplier is chosen already',async p=>{await list(p);await add(p,'Net suit',900);assert.deepEqual((await live(p))[0].slice(1),['Net suit',900,'S1']);},{arts:[],sup:[S1]});
run('list: no supplier saved yet: says where to add one, saves nothing',async p=>{await list(p);assert.match(await text(p,'#da-page'),/Suppliers/);await add(p,'Net suit',900);assert.equal((await live(p)).length,0);},{arts:[],sup:[]});
run('list: search by name, supplier and code',async p=>{
  await list(p);const f=async q=>{await p.fill('#da-find',q);return p.$$eval('#da-list [data-da]',e=>e.map(x=>x.dataset.da).sort());};
  assert.deepEqual(await f('cotton'),['a1','a3']);assert.deepEqual(await f('bela'),['a2']);assert.deepEqual(await f('DS-3'),['a3']);assert.deepEqual(await f('zzz'),[]);
});
run('list: another device sees it; a removed one stays removed; two devices with the same code get different ones',async p=>{
  await p.waitForFunction(()=>daList().length>0,null,{timeout:20000}); // the extra tabs are read after the main sync has ended
  assert.deepEqual((await live(p)).map(x=>x[1]).sort(),['Cotton Block Print','Cotton Phulkari']);
  assert.equal(typeof (await live(p))[0][2],'number');
  const c=(await live(p)).map(x=>x[0]);assert.equal(new Set(c).size,2);assert.ok(c.includes(1));
},{noLocal:true,arts:[ARTS[0],{...ARTS[2],n:1,createdAt:new Date(NOW).toISOString()},{...ARTS[1],gone:true}]});
run('list: reachable from its tab on Inventory',async p=>{
  await p.click('#bnav-inventory');await p.click('#inv-tab-ds');assert.ok(await p.locator('#da-list').isVisible());
});

// ── on the bill ──
for(const m of ['walk','online'])for(const [d,vp] of [['phone',PHONE],['laptop',LAPTOP]])run('bill, '+m+', '+d+': picking an article fills it and marks it dropship',async p=>{
  await bill(p,m);const i=await pick(p,'phulk','a1');const r=await row(p);
  assert.deepEqual([r.desc,r.costPrice,r.dsSupId,r.dsSupName,r.hsn,r.prodNo,r.dsArt],['Cotton Phulkari',1450,'S1','Amrit Textiles','520852','','a1']);
  assert.equal(r.dsDate,await p.evaluate(()=>today()));assert.equal(await p.inputValue('#idesc-'+i),'Cotton Phulkari');
  assert.ok(await p.locator('#idesc-'+i).isVisible());assert.match(await text(p,'#irow-'+i),/Dropship\W+Amrit Textiles/i);
  if(m==='walk')assert.doesNotMatch(await text(p,'#irow-'+i),/1,?450/); // the customer may be looking at the screen
  assert.ok(await wide(p));
},{vp});
run('bill: the search list shows own stock and dropship articles apart, without the cost',async p=>{
  await bill(p);const i=await search(p,'cotton');const t=await text(p,'#nsl-'+i);
  assert.match(t,/#7 · Cotton Lawn/);assert.match(t,/Dropship 2/);assert.doesNotMatch(t,/1,?450|\b800\b/);
  await p.click('#nsl-'+i+' [data-ns-tab=ds]');assert.equal(await p.locator('#nsl-'+i+' [data-da-pick]').count(),2);assert.doesNotMatch(await text(p,'#nsl-'+i),/#7 |1,?450|\b800\b/); // v15.48.0: one tap on the Dropship button
  await search(p,'ds-2');assert.equal(await p.locator('#nsl-'+i+' [data-da-pick="a2"]').count(),1);
  await search(p,'zzz');assert.match(await text(p,'#nsl-'+i),/No product matches/);
});
for(const m of ['walk','online'])run('bill, '+m+': the saved selling price fills in and counts in the total',async p=>{
  await bill(p,m);const i=await pick(p,'phulk','a1');assert.equal(await p.inputValue('#iprice-'+i),'1950');assert.equal((await row(p)).unitPrice,1950);assert.match(await text(p,'#itot-'+i),/1,950/);
  const v=await save(p,{ship:0});assert.equal(v.grandTotal,1950);
});
run('bill: another article brings its own price; a price changed by hand stays; no saved price leaves the box empty',async p=>{
  await bill(p);let i=await pick(p,'phulk','a1');await pick(p,'velvet','a2');assert.equal((await row(p)).unitPrice,3500);
  await p.fill('#iprice-'+i,'3300');await pick(p,'phulk','a1');assert.equal((await row(p)).unitPrice,3300);
  await p.evaluate(()=>addItem());i=await pick(p,'block','a3',1);assert.equal(await p.inputValue('#iprice-'+i),'');
},{arts:[ARTS[0],{...ARTS[1],price:'3500'},ARTS[2]]});
run('list: a selling price under the cost is saved with a warning; a bad one is refused',async p=>{
  await list(p);await add(p,'Low suit',900,'S1',800);assert.match(await p.locator('#toast').innerText(),/below the cost/i);assert.equal((await live(p)).length,4);
  for(const x of ['-5','1e9']){await add(p,'Odd suit',900,'S1',x);assert.equal((await live(p)).length,4,x);}
});
run('bill: a price typed before picking stays; an own-stock price does not',async p=>{
  await bill(p);let i=await id(p);await p.fill('#iprice-'+i,'2222');await pick(p,'phulk','a1');assert.equal((await row(p)).unitPrice,2222);
  await p.evaluate(()=>addItem());i=await id(p,1);await p.fill('#iprod-'+i,'7');assert.equal((await row(p,1)).unitPrice,1500);
  await pick(p,'velvet','a2',1);const r=await row(p,1);assert.equal(r.unitPrice,0);assert.equal(r.prodNo,'');assert.equal(r.costPrice,2600);
});
run('bill: changing the line to an own suit takes the dropship mark off, also with the keyboard still open',async p=>{
  await bill(p);const i=await pick(p,'phulk','a1');await p.click('#iprod-'+i);await p.keyboard.type('7');
  const r=await row(p);assert.deepEqual([r.dsSupId,r.dsArt||'',r.desc,r.costPrice,r.hsn],['','','Cotton Lawn',900,'520852']);
  assert.equal(await p.evaluate(()=>document.activeElement.id),'iprod-'+i);assert.doesNotMatch(await text(p,'#irow-'+i),/Amrit/);
});
run('bill: a suit marked dropship by hand keeps its mark when its number is typed',async p=>{
  await bill(p);const i=await id(p);await p.evaluate(i=>{toggleDSItem(i);updateItemDS(i,'dsSupId','S2');},i);await p.fill('#iprod-'+i,'7');assert.equal((await row(p)).dsSupId,'S2');
});
run('bill: supplier deleted since: still dropship, supplier waits to be chosen',async p=>{await bill(p);await pick(p,'velvet','a2');assert.equal((await row(p)).dsSupId,'__pending__');},{sup:[S1,{...S2,id:'S9'}]});
run('bill: customer tabs, an Order Slip and Edit keep the article',async p=>{
  await bill(p,'walk');const i=await pick(p,'phulk','a1');await p.fill('#iprice-'+i,'1950');
  assert.deepEqual(await p.evaluate(()=>{const e=expandItems(JSON.stringify(items))[0];return[e.dsArt,e.dsSupId,e.costPrice];}),['a1','S1',1450]);
  assert.equal(await p.evaluate(()=>'dsArt' in expandItems([{desc:'x'}])[0]),false);
});

// ── a bill made from the list = the same bill typed by hand, in every figure ──
const FIG=()=>{
  const v=invoices.map(i=>({...i,itemsArr:expandItems(i.itemsArr)})),b=gpBuild({invoices:v,creditNotes,debitNotes},today().slice(0,7));
  const strip=o=>JSON.parse(JSON.stringify(o,(k,x)=>['id','invId','key','refInvId'].includes(k)?undefined:x));
  return strip({gst:{t:b.totals,h:b.hsn,r:b.rows,d:b.docs,c:b.checks,s:b.interB2C,n:b.notes},book:v.map(sbInvoiceEntry),pl:_plCostOfSold(v),
    ds:_dsTotals(_dsRows(false)),rows:_dsRows(false).map(r=>({...r,inv:0})),own:suppliers.map(s=>supNetOutstanding(s.id)),cost:v.map(i=>i.costPrice),
    cpn:v.map(i=>cpnBillFigures(i,80)),bill:v.map(i=>buildInvoiceHTML({...i})),stock:inventory.map(p=>[p.prodNo,p.qty,p.qtySold]),wtb:vcWtbData(v,inventory,{months:'all'})});
};
for(const [n,o] of [['Punjab customer',{}],['other state, discount',{state:'Delhi',disc:75}],['no shipping amount yet',{paid:0}]])run('same figures as by hand: '+n,async()=>{
  const res=[];
  for(const hand of [false,true]){const {p}=await start();try{
    await bill(p);let i;
    if(hand){i=await id(p);await p.click('#irow-'+i+' .vc-morelk'); /* v15.53.0: name, cost and dropship wait behind one link */await p.fill('#idesc-'+i,'Cotton Phulkari');await p.fill('#iprice-'+i,'1950');await p.fill('#icost-'+i,'1450');await p.evaluate(i=>{toggleDSItem(i);updateItemDS(i,'dsSupId','S1');},i);}
    else i=await pick(p,'phulk','a1'); // the price comes from the list
    await p.evaluate(()=>addItem());const j=await id(p,1);await p.fill('#iprod-'+j,'7'); // one own suit on the same bill
    const inv=await save(p,o);assert.equal(!!inv.itemsArr[0].dsArt,!hand);
    const f=await p.evaluate(FIG);await p.evaluate(()=>{showSubPage('pl');setPLPeriod('thismonth');});f.pl2=await p.evaluate(()=>document.getElementById('pl-content').innerText);
    // cancelled afterwards
    await p.evaluate(()=>{invoices[0].invoiceStatus='Cancelled';});f.void=await p.evaluate(FIG);res.push(f);
    assert.deepEqual(p.errors,[]);
  }finally{await p.close2();}}
  assert.deepEqual(res[0],res[1]);
  const g=res[0];assert.equal(g.own.reduce((a,b)=>a+b,0),0);assert.equal(g.ds.S1.suitDue,1450);assert.equal(g.ds.S1.articles,1);assert.deepEqual(g.stock,[[7,2,1]]);assert.equal(g.cost[0],2350);
  assert.equal(g.gst.h.filter(h=>h.hsn==='520852').reduce((a,h)=>a+h.qty,0),2);assert.doesNotMatch(g.bill[0],/DS-1|Amrit|1,?450/);
  const x=g.gst.t;assert.ok(Math.abs(x.taxable+x.gst-x.value)<0.011);if(o.state)assert.ok(x.igst>0&&x.cgst===0);else assert.ok(x.cgst>0&&x.igst===0);
});
run('a changed cost is for new bills only; a removed article leaves old bills as they are',async p=>{
  await bill(p);let i=await pick(p,'phulk','a1');await p.fill('#iprice-'+i,'1950');const a=await save(p);
  await list(p);await p.click('[data-da="a1"]');await p.fill('#da-cost','1600');await p.click('#da-save');
  assert.equal(await p.evaluate(()=>invoices[0].itemsArr[0].costPrice),1450);
  assert.equal(await p.evaluate(()=>invoices[0].itemsArr[0].unitPrice),1950);
  await bill(p);await pick(p,'phulk','a1');assert.equal((await row(p)).costPrice,1600);
  await p.evaluate(()=>daRemove('a1'));assert.equal(await p.evaluate(()=>_dsRows(false)[0].suitCost),1450);
});
run('quantity 2, one from own stock: the split keeps working',async p=>{
  await bill(p);const i=await pick(p,'phulk','a1');await p.fill('#iprice-'+i,'1950');await p.evaluate(i=>updateItem(i,'qty',2),i);await p.evaluate(i=>toggleDSItem(i,1),i);
  const r=await p.evaluate(()=>items.map(x=>[!!x.dsSupId,x.qty,x.costPrice,x.dsArt||'']));assert.deepEqual(r.sort(),[[false,1,1450,''],[true,1,1450,'a1']]);
  assert.equal(await p.evaluate(()=>vcOneLine(items).length),1);
});

// ── kept out of the catalogue and the stock ──
run('never in Inventory, stock count, price list or the customer catalogue',async(p,be)=>{
  await list(p);await add(p,'Secret Suit',777,'S1');await p.waitForTimeout(1500);
  assert.deepEqual(await p.evaluate(()=>inventory.map(x=>x.prodNo)),[7]);
  assert.ok(!be.log.some(l=>/Catalogue|Inventory/.test(l.sheet||'')&&/write/.test(l.action||'')&&/Secret/.test(decodeURIComponent(l.url||''))));
  assert.doesNotMatch(await p.evaluate(()=>{vcInvTab('');renderInventory();return document.getElementById('page-inventory').innerText;}),/Secret Suit|Cotton Phulkari/);
  assert.doesNotMatch(require('fs').readFileSync(__dirname+'/../catalogue.html','utf8'),/DropArticles/);
});

// ── bad input ──
const X='"><img src=x onerror="window.__x=1">\'); window.__x=1;//';
run('security: code typed as a name, id or supplier never runs',async p=>{
  await list(p);await add(p,X.slice(0,60),50,'S1');await p.fill('#da-find','img');await p.waitForTimeout(200);
  await p.fill('#da-find','');for(let k=0;k<await p.locator('#da-list [data-da]').count();k++)await p.locator('#da-list [data-da]').nth(k).click(); // the list is drawn again after each tap
  await bill(p);const i=await search(p,'img');await p.waitForTimeout(200);for(const b of await p.$$('#nsl-'+i+' [data-da-pick]')){await b.click();break;}
  await p.waitForTimeout(300);assert.equal(await p.evaluate(()=>window.__x),undefined);assert.ok(await wide(p));
},{arts:[A(X,1,X,100),A('b',2,'img '+X,'x"><script>window.__x=1</script>',{supId:X})],sup:[S1,{id:X,name:X,updatedAt:T0}]});
run('security: broken saved data does not stop the list or the bill',async p=>{
  await list(p);assert.doesNotMatch(await text(p,'#da-list'),/NaN|undefined|null/);await bill(p);const i=await search(p,'s');assert.ok(await p.locator('#nsl-'+i).isVisible());
},{arts:[A('b1','x',null,'abc'),A('b2',-4,'Suit '+'long '.repeat(60),-20),{id:'b3'},A('b4',1e9,'Suit',5e9)]});
run('a long list stays quick',async p=>{
  await list(p);const ms=await p.evaluate(()=>{const t=performance.now();daRender();daMatches('suit 9');return performance.now()-t;});assert.ok(ms<400,'took '+ms);
},{arts:Array.from({length:1000},(_,k)=>A('m'+k,k+1,'Suit '+k,100+k))});
(async()=>{let p=0,f=0;const only=process.env.ONLY;for(const t of tests){if(only&&!t.n.includes(only))continue;try{await t.f();p++;console.log('PASS '+t.n);}catch(e){f++;console.log('FAIL '+t.n+'\n   '+String(e.message).slice(0,600));}}console.log(p+' passed, '+f+' failed');process.exit(f?1:0);})();
