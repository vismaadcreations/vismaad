// v15.48.0: the bill's name search has two buttons, My stock and Dropship, each with its number of matches, so that dropship articles need no scrolling. Made-up data only.
const {makeBackend,openApp,waitIdle}=require('./harness');const assert=require('assert');
const NOW=Date.now(),T0=new Date(NOW-36e5).toISOString(),D=n=>new Date(NOW-n*864e5).toISOString().slice(0,10),X='"><img src=x onerror=window.hk=1>';
const VPS=[['very small phone',{width:320,height:640}],['phone',{width:390,height:844}],['laptop',{width:1366,height:768}]],PH=VPS[1][1];
const SUP=[{id:'S1',name:'Amrit Textiles',updatedAt:T0},{id:'S2',name:'Bela Fabrics',updatedAt:T0}];
const A=(id,n,name,cost,o)=>({id,n,name,cost,price:cost+500,supId:'S1',createdAt:new Date(NOW-864e5+n*1000).toISOString(),updatedAt:T0,...o});
const ARTS=[A('a1',1,'Cotton Phulkari',1451),A('a2',2,'Velvet Bridal',2601,{supId:'S2'}),A('a3',3,'Cotton Block Print',801)];
const P=(n,name,qty,o)=>({prodNo:n,name,hsn:'520852',fabric:'',sellPrice:1500,cost:900,qty,qtyOriginal:5,dateAdded:'2026-11-01',variants:[],updatedAt:T0,...o});
const STK=[...Array.from({length:12},(_,k)=>P(k+10,'Cotton Lawn '+(k+1),3)),P(40,'Cotton Old',0),P(41,'Peach Chanderi',0),P(42,'Silk Beads',2)];
const L=(art,o)=>({prodNo:'',desc:'Suit',qty:1,unitPrice:1950,hsn:'520852',costPrice:1450,dsSupId:'S1',dsSupName:'Amrit Textiles',dsDate:D(1),dsArt:art,...o});
const I=(id,day,items,o)=>({id,invNo:id,invDate:D(day),invUpdatedAt:T0,createdAt:T0,custName:'Asha Test',items,subtotal:1950,grandTotal:1950,invoiceStatus:'Active',...o});
const SET={address:'Addr 1',phone:'9999999999',bizName:'Test Biz',gstin:'03ABCDE1234F1Z5',gstEnabled:true,gstStartDate:'2026-04-01',upiId:'',updatedAt:T0};
const tests=[];
async function start(vp,o={}){
  const arts=o.arts||ARTS,sup=o.sup||SUP,stk=o.stk||STK,inv=o.inv||[],be=makeBackend();
  Object.assign(be.sheets,{Suppliers:sup,Inventory:stk.map(p=>({...p,variants:'[]'})),Settings:[{id:'settings',...SET}],DropArticles:arts.map(x=>Object.fromEntries(Object.entries(x).map(([k,v])=>[k,String(v)])))});
  const p=await openApp(be,{vc_s:SET,vc_sup:sup,vc_stk:stk,vc_ds_articles:arts});await p.setViewportSize(vp||PH);await p.waitForTimeout(1200);await waitIdle(p,60000);
  await p.evaluate(({inv,m})=>{invoices=inv;showPage('invoice',document.getElementById('bnav-invoice'));vcFormMode(m);},{inv,m:o.mode||'online'});
  p.id=await p.evaluate(()=>items[0].id);p.box='#nsl-'+p.id;p.inp='#iname-'+p.id;
  if(!await p.locator(p.inp).isVisible())await p.click('#vc-nsbtn-'+p.id);
  return p;
}
const T=(n,vp,f,o)=>tests.push({n,f:async()=>{const p=await start(vp,o);try{await f(p);assert.deepEqual(p.errors,[]);}finally{await p.close2();}}});
const tabs=p=>p.locator(p.box+' [role=tab]').allInnerTexts().then(l=>l.map(x=>x.replace(/\s+/g,' ').trim()));
const on=p=>p.locator(p.box+' [role=tab][aria-selected=true]').innerText().then(x=>x.replace(/\s+/g,' ').trim());
const arts=p=>p.locator(p.box+' [data-da-pick]').evaluateAll(l=>l.map(x=>x.dataset.daPick));
const stock=p=>p.locator(p.box+' [onclick^="_nsPick"]').count();
const go=(p,k)=>p.click(p.box+' [data-ns-tab="'+k+'"]');

for(const [l,vp] of VPS)for(const mode of ['online','walk'])T('Buttons ('+l+', '+mode+'): numbers on both, My stock first, one tap to Dropship, easy to tap, stay in view',vp,async p=>{
  await p.fill(p.inp,'cotton');assert.deepEqual(await tabs(p),['My stock 13','Dropship 2']);assert.equal(await on(p),'My stock 13');
  assert.equal(await stock(p),13);assert.deepEqual(await arts(p),[]);
  await p.evaluate(b=>{const e=document.querySelector(b);e.scrollTop=e.scrollHeight;},p.box);
  const m=await p.evaluate(b=>{const e=document.querySelector(b),r=e.getBoundingClientRect();return{wide:document.documentElement.scrollWidth>innerWidth+1||e.scrollWidth>e.clientWidth+1,t:[...e.querySelectorAll('[role=tab]')].map(x=>{const q=x.getBoundingClientRect();return{h:q.height,in:q.top>=r.top-1&&q.bottom<=r.bottom,one:x.scrollWidth<=x.clientWidth+1};})};},p.box);
  assert.equal(m.wide,false);m.t.forEach(x=>{assert.ok(x.h>=38,'height '+x.h);assert.ok(x.in);assert.ok(x.one);});
  await go(p,'ds');assert.equal(await on(p),'Dropship 2');assert.deepEqual((await arts(p)).sort(),['a1','a3']);assert.equal(await stock(p),0);
  assert.equal(await p.evaluate(b=>document.querySelector(b).scrollTop,p.box),0);
  assert.equal(await p.evaluate(()=>document.activeElement.id),p.inp.slice(1)); // the keyboard stays open
  assert.doesNotMatch(await p.innerText(p.box),/1,?451|\b801\b/); // never the cost
  if(process.env.SHOT)await p.screenshot({path:process.env.SHOT+l.replace(/ /g,'')+'-'+mode+'.png'});
},{mode});
T('A tapped button stays while typing goes on; a new search starts on My stock',PH,async p=>{
  await p.fill(p.inp,'cot');await go(p,'ds');await p.fill(p.inp,'cotton');assert.equal(await on(p),'Dropship 2');
  await go(p,'stock');assert.equal(await on(p),'My stock 13');await go(p,'ds');
  await p.fill(p.inp,'');assert.equal(await p.isVisible(p.box),false);await p.fill(p.inp,'cotton');assert.equal(await on(p),'My stock 13');
  await go(p,'ds');await p.click(p.box+' .ns-x');await p.focus('#iprod-'+p.id);await p.focus(p.inp);assert.equal(await on(p),'My stock 13');
});
T('Opens on Dropship by itself when nothing is in stock; back to My stock when the word fits stock',PH,async p=>{
  await p.fill(p.inp,'velvet');assert.equal(await on(p),'Dropship 1');assert.deepEqual(await tabs(p),['My stock 0','Dropship 1']);assert.deepEqual(await arts(p),['a2']);
  assert.ok(await p.isDisabled(p.box+' [data-ns-tab=stock]'));
  await p.fill(p.inp,'cotton');assert.equal(await on(p),'My stock 13');
  await p.fill(p.inp,'silk');assert.equal(await on(p),'My stock 1');assert.ok(await p.isDisabled(p.box+' [data-ns-tab=ds]'));
});
T('Only out of stock and dropship match: Dropship opens, the old suit is one tap away',PH,async p=>{
  await p.fill(p.inp,'peach');assert.equal(await on(p),'Dropship 1');await go(p,'stock');assert.match(await p.innerText(p.box),/out of stock[\s\S]*#41 · Peach Chanderi/i);
},{arts:[...ARTS,A('a4',4,'Peach Organza',900)]});
T('Tapped Dropship, then a word with no dropship article shows the stock instead of an empty list',PH,async p=>{
  await p.fill(p.inp,'cotton');await go(p,'ds');await p.fill(p.inp,'silk');assert.equal(await on(p),'My stock 1');assert.equal(await stock(p),1);
});
T('Out-of-stock suits stay at the bottom of My stock and can still be picked',PH,async p=>{
  await p.fill(p.inp,'cotton');assert.match(await p.innerText(p.box),/#21 · Cotton Lawn 12[\s\S]*out of stock[\s\S]*#40 · Cotton Old · 0 left/i);
  await p.fill(p.inp,'chanderi');assert.equal(await on(p),'My stock 1');assert.match(await p.innerText(p.box),/Peach Chanderi/);
});
T('"ds" shows only dropship articles; "ds cotton" searches in them; also DS and ds-2',PH,async p=>{
  for(const [q,n] of [['ds',3],['DS ',3],['ds cotton',2],['cotton ds',2],['ds bela',1],['ds-2',1],['ds2',1],['ds 2',1]]){
    await p.fill(p.inp,q);assert.equal(await on(p),'Dropship '+n,q);assert.equal((await arts(p)).length,n,q);assert.equal(await stock(p),0,q);}
  await p.fill(p.inp,'ds beads');assert.equal(await stock(p),0);assert.match(await p.innerText(p.box),/No dropship article matches/i);
  await p.fill(p.inp,'beads');assert.equal(await on(p),'My stock 1'); // a word that only contains "ds" is an ordinary word
});
T('Dropship: billed most recently on top, then the newest added; a cancelled bill does not count',PH,async p=>{
  await p.fill(p.inp,'ds');assert.deepEqual(await arts(p),['a1','a3','a5','a4','a2']);
},{arts:[...ARTS,A('a4',4,'Net Suit',700),A('a5',5,'Crepe Suit',750)],inv:[
  I('N1',9,[L('a1')]),I('N2',2,[L('')]),I('N3',4,[L('a3'),L('gone')]),I('N4',1,[L('a2')],{invoiceStatus:'Cancelled'}),I('N5',2,[L('a1')])]});
T('No billed article: newest added first',PH,async p=>{await p.fill(p.inp,'ds');assert.deepEqual(await arts(p),['a3','a2','a1']);});
T('Picking from each button fills the bill and closes the list',PH,async p=>{
  await p.fill(p.inp,'cotton');await go(p,'ds');await p.click(p.box+' [data-da-pick=a1]');
  let r=await p.evaluate(()=>({...items[0]}));assert.equal(r.desc,'Cotton Phulkari');assert.equal(r.dsArt,'a1');assert.equal(+r.costPrice,1451);assert.equal(+r.unitPrice,1951);assert.equal(r.dsSupId,'S1');
  assert.equal(await p.isVisible(p.box),false);
  if(!await p.locator(p.inp).isVisible())await p.click('#vc-nsbtn-'+p.id);
  await p.fill(p.inp,'silk');await p.click(p.box+' [onclick^="_nsPick"]');r=await p.evaluate(()=>({...items[0]}));assert.equal(+r.prodNo,42);assert.ok(!r.dsArt);assert.ok(!r.dsSupId);
});
T('Two suits on one bill: each search has its own button',PH,async p=>{
  await p.fill(p.inp,'cotton');await go(p,'ds');await p.evaluate(()=>addItem());const j=await p.evaluate(()=>items[1].id);
  if(!await p.locator('#iname-'+j).isVisible())await p.click('#vc-nsbtn-'+j);
  await p.fill('#iname-'+j,'cotton');assert.match(await p.innerText('#nsl-'+j+' [aria-selected=true]'),/My stock/);
});
T('No dropship articles saved: the list looks as before, without buttons',PH,async p=>{
  await p.fill(p.inp,'cotton');assert.deepEqual(await tabs(p),[]);assert.match(await p.innerText(p.box),/12 in stock/);assert.equal(await stock(p),13);
  await p.fill(p.inp,'zzz');assert.match(await p.innerText(p.box),/No product matches/);
},{arts:[]});
T('Nothing matches anywhere: says so',PH,async p=>{await p.fill(p.inp,'zzz');assert.match(await p.innerText(p.box),/No product matches/);assert.deepEqual(await tabs(p),['My stock 0','Dropship 0']);});
T('Security: code in a name, an id or the search box never runs; damaged bills do not stop the search',PH,async p=>{
  for(const q of [X,'ds '+X,'img','ds','__proto__','ds constructor']){await p.fill(p.inp,q);await p.waitForTimeout(80);}
  await p.fill(p.inp,'ds');await p.locator(p.box+' [data-da-pick]').first().click();await p.waitForTimeout(200);
  assert.equal(await p.evaluate(()=>window.hk),undefined);
},{arts:[A(X,1,'img '+X,100),A('__proto__',2,'img two',100)],sup:[{id:'S1',name:X,updatedAt:T0}],stk:[P(5,'img '+X,2)],
  inv:[I('B1',1,null),I('B2',1,[null,L('__proto__')],{invDate:null}),I('B3',1,'broken'),I('B4',1,[L({a:1})],{invDate:X})]});
T('Stays quick with 1,000 articles and 3,000 bills',PH,async p=>{
  const ms=await p.evaluate(()=>{const l=[];for(let k=0;k<3000;k++)l.push({id:'Q'+k,invDate:'2026-10-0'+(k%9+1),items:[{dsArt:'m'+(k%1000)}]});invoices=l;const t=performance.now();for(let k=0;k<5;k++)_nsInput(items[0].id,'suit '+k);return(performance.now()-t)/5;});assert.ok(ms<150,'took '+ms);
},{arts:Array.from({length:1000},(_,k)=>A('m'+k,k+1,'Suit '+k,100+k))});
(async()=>{let p=0,f=0;const only=process.env.ONLY;for(const t of tests){if(only&&!t.n.includes(only))continue;try{await t.f();p++;console.log('PASS '+t.n);}catch(e){f++;console.log('FAIL '+t.n+'\n   '+String(e.message).slice(0,500));}}console.log(p+' passed, '+f+' failed');process.exit(f?1:0);})();
