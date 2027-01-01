// v15.75.0: two things that happen at the same moment. Two reads of one sheet in the same millisecond are both answered; a bill changed
// on two devices in the same second keeps both changes. Made-up data only.
const {makeBackend,openApp,waitIdle}=require('./harness');const assert=require('assert');
const iso=ms=>new Date(ms).toISOString(),T0=iso(Date.now()-5*864e5+123);
const bill=()=>({id:'9001',invNo:'T-1',invDate:'2026-12-20',fy:'2026-27',custName:'Test Buyer',custPhone:'9000000001',custState:'Punjab',isIntra:true,isGST:false,suitsTotal:1500,grandTotal:1500,costPrice:700,shippingCost:50,shipping:0,discount:0,itemCount:1,itemsArr:[{desc:'Test Suit',unitPrice:1500,qty:1,prodNo:'',hsn:'540754',costPrice:700,dsSupId:'ds_1',dsSupName:'Test Supplier',dsDate:'2026-12-20',dsPaid:false}],status:'Pending',isShipped:false,invoiceStatus:'Active',dispatchMethod:'courier',notes:'',invUpdatedAt:T0});
const SUP={id:'ds_1',name:'Test Supplier',phone:'',gstin:'',address:'',updatedAt:T0};
const row=b=>({...b,itemsArr:JSON.stringify(b.itemsArr)});
const open=async(be,b)=>{const p=await openApp(be,{vc_inv:[b],vc_sup:[SUP],vc_ds_sup_fix:'x',vc_last_sync_time:Date.now()-3600e3});await waitIdle(p,60000);return p;};
const sync=async p=>{await waitIdle(p,60000);await p.evaluate(()=>syncAll(true));await waitIdle(p,60000);};
const tests=[],T=(n,f)=>tests.push({n,f});
const see=p=>p.evaluate(()=>{const i=invoices[0],a=expandItems(i.itemsArr)[0];return{paid:!!a.dsPaid,notes:i.notes||'',left:Object.keys(_invBase).length,diff:Object.keys(_invDiff).length,told:_invTold.length};});

T('unit: when a time here and a time in the sheet are the same change',async()=>{const p=await open(makeBackend(),bill());try{
  const s='2026-12-30T10:00:0';assert.deepEqual(await p.evaluate(s=>[[s+'1.300Z',s+'1.300Z'],[s+'1.300Z',s+'1.000Z'],[s+'1.000Z',s+'1.300Z'],[s+'1.700Z',s+'2.000Z'],[s+'2.000Z',s+'1.700Z'],['',''],['x',s+'1.000Z']].map(([a,b])=>_ivSame(a,b)),s),[true,true,false,false,false,true,false]);
}finally{await p.close2();}});
// v15.87.0: two saves in the same millisecond that also draw the same random number
T('saves at the same moment: each gets its own answer, a refused one is never taken for saved',async()=>{const be=makeBackend();be.opts.failIds=new Set(['901']);const p=await open(be,bill());try{
  const r=await p.evaluate(async()=>{const D=Date.now,R=Math.random,t=D();Date.now=()=>t;Math.random=()=>.5659;const l=[900,901,902,901].map(n=>_gsWriteOne('Inventory',{prodNo:n,name:'x'}));Date.now=D;Math.random=R;return Promise.all(l.map(x=>Promise.race([x,new Promise(r=>setTimeout(()=>r('no answer'),4000))])));});
  assert.deepEqual(r,[true,false,true,false]);assert.deepEqual(p.errors,[]);assert.deepEqual(await p.evaluate(()=>Object.keys(window).filter(k=>/^_w\d/.test(k))),[],'none left behind');
}finally{await p.close2();}});
T('the names of all requests that save or sign in differ at the same moment',async()=>{const p=await open(makeBackend(),bill());try{
  assert.equal(await p.evaluate(()=>{const D=Date.now,R=Math.random;Date.now=()=>5;Math.random=()=>.5;const n=new Set(Array.from({length:1000},()=>_cbName('_w')));Date.now=D;Math.random=R;return n.size;}),1000);
  const src=require('fs').readFileSync(process.env.APP||require('path').join(__dirname,'..','index.html'),'utf8');assert.deepEqual(src.match(/const cb ?= ?'\w+' ?\+ ?Date\.now\(\) ?\+ ?Math\.floor\(Math\.random\(\) ?\* ?9999\)/g),null);
}finally{await p.close2();}});
T('two reads of one sheet in the same millisecond are both answered, no error',async()=>{const be=makeBackend();be.sheets.PayRecs=[{id:'U1'}];const p=await open(be,bill());try{
  const r=await p.evaluate(async()=>{const D=Date.now,t=D();Date.now=()=>t;const had=new Set(Object.keys(window)),l=[gsRead('PayRecs'),gsRead('PayRecs'),gsRead('Coupons'),gsRead('PayRecs')];window.__mine=Object.keys(window).filter(k=>/^_gs_/.test(k)&&!had.has(k));Date.now=D;return Promise.all(l.map(x=>Promise.race([x.then(r=>r.length),new Promise(r=>setTimeout(()=>r('no answer'),4000))])));});
  assert.deepEqual(r,[1,1,0,1]);assert.deepEqual(p.errors,[]);// only these four: the app may have reads of its own under way
  assert.deepEqual(await p.evaluate(()=>[__mine.length,__mine.filter(k=>k in window).length]),[4,0],'four names, none left behind');
}finally{await p.close2();}});
// A = paid mark at second+a ms, B = note at second+b ms, both not sent yet, then both sync
for(const [n,a,b] of [['first on the full second',0,300],['second on the full second',700,1000],['both within one second',1,301],['first later on the full second',1000,700],['the very same millisecond',5,5],['the very same full second',0,0],['two seconds apart',0,2000]])T('a bill changed on two devices, '+n+': both changes everywhere',async()=>{
  const be=makeBackend();be.sheets.Invoices=[row(bill())];be.sheets.Suppliers=[SUP];const [A,B]=await Promise.all([open(be,bill()),open(be,bill())]);try{
    be.opts.failIds=new Set(['9001']);const s=Math.floor(Date.now()/1000)*1000-5000;
    await A.evaluate(t=>{const i=invoices[0],x=expandItems(i.itemsArr);x[0].dsPaid=true;x[0].dsPaidDate='2026-12-24';i.itemsArr=x;i.invUpdatedAt=new Date(t).toISOString();save();},s+a);
    await B.evaluate(t=>{const i=invoices[0];i.notes='from B';i.invUpdatedAt=new Date(t).toISOString();save();},s+b);
    be.opts.failIds=null;for(const p of [A,B,A,B])await sync(p);
    const want={paid:true,notes:'from B',left:0,diff:0,told:0};assert.deepEqual(await see(A),want,'device A');assert.deepEqual(await see(B),want,'device B');
    const r=be.sheets.Invoices[0];assert.deepEqual([JSON.parse(r.itemsArr)[0].dsPaid,r.notes],[true,'from B'],'sheet');assert.deepEqual([...A.errors,...B.errors],[]);
  }finally{await A.close2();await B.close2();}});
T('the sheet drops the milliseconds of an own change: no question, no clash, nothing sent twice',async()=>{const be=makeBackend();be.sheets.Invoices=[row(bill())];be.sheets.Suppliers=[SUP];const p=await open(be,bill());try{
  await p.evaluate(()=>{const i=invoices[0];i.notes='mine';i.invUpdatedAt=new Date(Math.floor(Date.now()/1000)*1000-2000+345).toISOString();save();return gsWriteConfirmed(SHEETS.invoices,flattenInvoice(i));});
  const r=be.sheets.Invoices[0];r.invUpdatedAt=r.invUpdatedAt.replace('.345Z','.000Z');await p.evaluate(()=>{_qsForceFull=true;});const n=be.log.filter(l=>l.sheet==='Invoices').length;await sync(p);await sync(p);
  assert.deepEqual(await see(p),{paid:false,notes:'mine',left:0,diff:0,told:0});assert.equal(be.log.filter(l=>l.sheet==='Invoices').length,n);
}finally{await p.close2();}});
T('the same, when the answer to the save was lost: taken as saved',async()=>{const be=makeBackend();be.sheets.Invoices=[row(bill())];be.sheets.Suppliers=[SUP];const p=await open(be,bill());try{
  be.opts.failIds=new Set(['9001']);const t=await p.evaluate(()=>{const i=invoices[0];i.notes='mine';i.invUpdatedAt=new Date(Math.floor(Date.now()/1000)*1000-2000+345).toISOString();save();return i.invUpdatedAt;});
  be.sheets.Invoices=[{...row(bill()),notes:'mine',invUpdatedAt:t.replace('.345Z','.000Z')}];be.opts.failIds=null;await p.evaluate(()=>{_qsForceFull=true;});await sync(p);await sync(p);
  assert.deepEqual(await see(p),{paid:false,notes:'mine',left:0,diff:0,told:0});
}finally{await p.close2();}});
(async()=>{const only=process.env.ONLY,l=tests.filter(t=>!only||t.n.includes(only));let bad=0,i=0;await Promise.all([0,1].map(async()=>{while(i<l.length){const t=l[i++];try{await t.f();console.log('PASS',t.n);}catch(e){bad++;console.log('FAIL',t.n,'\n   ',String(e.message).split('\n').slice(0,14).join(' | ').slice(0,500));}}}));console.log(`\n${l.length-bad} passed, ${bad} failed`);process.exit(bad?1:0);})();
