// v15.31.0: a supplier's id is only ever text on screen; purchase dates from another device are put right in the sync. Made-up data only.
const {makeBackend,openApp,waitIdle}=require('./harness');const assert=require('assert');
const T0='2026-12-20T06:00:00.000Z',LONG='Sat Dec 12 2026 00:00:00 GMT+0530 (India Standard Time)';
const BAD=[`"><img src=x onerror="window.__x=1">`,`');window.__x=1;('`,`a\\');window.__x=1;//`,`&#39;);window.__x=1;(&#39;`];
const sup=o=>Object.assign({id:'S1',name:'Amrit Textiles',openingOwed:500,openingTheyOwe:0,updatedAt:T0},o||{});
const line=o=>Object.assign({id:1,prodNo:12,desc:'Pink Suit',hsn:'540754',qty:1,unitPrice:1000,costPrice:600,discType:'rs',discVal:'',disc:0,dsSupId:'S1',dsSupName:'Amrit Textiles',dsDate:'2026-12-10'},o||{});
const inv=items=>({id:'A',invNo:'INV-A',invDate:'2026-12-10',suitsTotal:1000,shipping:0,shippingCost:0,discount:0,grandTotal:1000,invoiceStatus:'Active',status:'Pending',isGST:false,custName:'Cust A',custPhone:'9000000001',custState:'Delhi',itemsArr:items,updatedAt:T0});
const pur=o=>Object.assign({id:'p1',date:LONG,supplier:'Courier Co',desc:'Receipt',amount:118,gstRate:18,gstAmt:18,updatedAt:T0},o||{});
const J=x=>JSON.parse(JSON.stringify(x)),tests=[];
const run=(n,x,f)=>tests.push({n,f:async()=>{
  const be=makeBackend();be.sheets.Suppliers=J(x.sup||[sup()]);be.sheets.Invoices=J(x.inv||[]);be.sheets.Purchases=J(x.pur||[]);
  const p=await openApp(be,{vc_inv:x.inv||[],vc_sup:x.sup||[sup()],vc_bills:x.bills||[],vc_stxn:x.stxn||[],vc_pur:x.localPur||[]});
  await p.waitForTimeout(1200);await waitIdle(p,60000);
  try{await f(p,be);assert.deepEqual(p.errors,[]);}finally{await p.close2();}
}});
const ran=p=>p.evaluate(async()=>{await new Promise(r=>setTimeout(r,200));return window.__x||0;});
// Every button on the page is pressed with the real function replaced, so the id each one passes on is seen.
for(const [k,id] of BAD.entries())run('Supplier id is plain text on Suppliers & Bills, and buttons still get the right id: '+(k+1),{sup:[sup({id})],inv:[inv([line({dsSupId:id})])],bills:[{id:'b"1',supId:id,billNo:'7',amount:100,date:'2026-12-01',payments:[]}]},async p=>{
  const got=await p.evaluate(()=>{const got=[];for(const f of['openEditSupplier','deleteSupplier','openAddBill','openStxnPayModal','openStxnCreditModal','openStxnReturnModal','setSupTab','openPayModal','openEditBill','deleteBill'])window[f]=(...a)=>got.push([f,...a]);window.uiSheet=(t,items)=>items.forEach(i=>i.fn()); // v15.41.0: most actions are under …
    _supOpen.add(suppliers[0].id);
    const d=document.createElement('div');d.innerHTML=_buildSuppliersPageHTML();document.body.append(d);d.querySelectorAll('[onclick]').forEach(b=>{if(!/openAddSupplier|showSubPage/.test(b.getAttribute('onclick')))b.click();});
    if(d.querySelectorAll('img').length)got.push('IMG');return got;});
  const one=f=>[...new Set(got.filter(g=>g[0]===f).map(g=>g[1]))];
  for(const f of['openEditSupplier','deleteSupplier','openAddBill','openStxnPayModal','openStxnCreditModal','openStxnReturnModal'])assert.deepEqual(one(f),[id],f);
  assert.deepEqual(one('setSupTab'),[id]);assert.deepEqual(one('openPayModal'),['b"1']);assert.deepEqual(one('deleteBill'),['b"1']);assert(!got.includes('IMG'));assert.equal(await ran(p),0);});
run('Supplier id and name are plain text in the supplier lists',{sup:[sup({id:BAD[0]})]},async p=>{
  const r=await p.evaluate(([id])=>{openAddBill(id);const a=[...document.querySelectorAll('option')].filter(o=>o.value===id).length;return[a,document.querySelectorAll('img[src="x"]').length];},[BAD[0]]);
  assert(r[0]>=1);assert.equal(r[1],0);assert.equal(await ran(p),0);});
run('No raw supplier id or name is left in the page code',{},async()=>{
  const s=require('fs').readFileSync(require('path').join(__dirname,'../index.html'),'utf8');
  assert(!/value="\$\{s\.id\}"/.test(s));assert(!/value="' \+ s\.id \+ '"/.test(s));assert(!/\+\(it\.dsSupName\|\|'Supplier'\)/.test(s));});
run('Ledger shows & and an apostrophe as typed',{bills:[{id:'b1',supId:'S1',billNo:"A&B's 7",desc:'<b>Silk & "zari"</b>',amount:100,date:'2026-12-01',payments:[{id:'q',amount:40,date:'2026-12-02',mode:'UPI',ref:"R&D's"}]}],
  stxn:[{id:'t1',supplierId:'S1',type:'return',prodNo:'<i>5</i>',prodDesc:"Girl's & suit",qty:1,amount:10,date:'2026-12-03',reason:'a<b',note:"it's & ok"}]},async p=>{
  const t=await p.evaluate(()=>{_supOpen.add('S1');_supTab.S1='ledger';const d=document.createElement('div');d.innerHTML=_buildSuppliersPageHTML();return[d.textContent,[...d.querySelectorAll('b,i')].filter(x=>!x.closest('.sup-h,.pp-boxes')&&x.textContent!=='›').length];});
  for(const x of["A&B's 7",'<b>Silk & "zari"</b>',"R&D's","Girl's & suit",'<i>5</i>','a<b',"it's & ok"])assert(t[0].includes(x),x);assert.doesNotMatch(t[0],/&amp;|&#39;|&lt;/);assert.equal(t[1],0);});
const pl=p=>p.evaluate(()=>_plPeriodData('all','all').pur.map(x=>[x.id,x.date]));
run('A purchase from another device counts in P&L at once, and after a restart',{pur:[pur()]},async p=>{
  assert.deepEqual(await pl(p),[['p1','2026-12-12']]);await p.reload();await p.waitForTimeout(1500);assert.deepEqual(await pl(p),[['p1','2026-12-12']]);});
run('A long date already saved on this device is put right too; sorted by date',{pur:[pur({id:'p2',date:'2026-12-01'})],localPur:[pur()]},async p=>assert.deepEqual(await pl(p),[['p2','2026-12-01'],['p1','2026-12-12']]));
run('An unreadable or empty purchase date is kept as it came and not counted',{pur:[pur({date:'zzz'}),pur({id:'p2',date:''})]},async p=>{
  assert.deepEqual(await pl(p),[]);assert.deepEqual(await p.evaluate(()=>purchases.map(x=>x.date||'').sort()),['','zzz']);});
run('Courier Spend counts the purchase in its month; nothing is written back to the Sheet',{pur:[pur()]},async(p,be)=>{
  assert.equal(await p.evaluate(()=>purchases[0].updatedAt),T0);assert.equal(JSON.stringify(be.log).split('"p1"').length-1,0);
  assert.equal(await p.evaluate(()=>purchases.filter(x=>String(x.date).slice(0,10)>='2026-12-01'&&String(x.date).slice(0,10)<='2026-12-31').length),1);});
(async()=>{let bad=0;const [k,n]=(process.env.PART||'0/1').split('/').map(Number);for(const [i,t] of tests.entries()){if(i%n!==k%n||(process.env.ONLY&&!t.n.includes(process.env.ONLY)))continue;try{await t.f();console.log('PASS',t.n);}catch(e){bad++;console.log('FAIL',t.n,'\n   ',String(e.message).slice(0,300));}}console.log(bad?bad+' failed':'ALL PASS');process.exit(bad?1:0);})();
