// v15.19.0 / Code.gs v18: the owner's review list (1 to 6, 8, 16, 17, 22). Unit, integration (real browser, fake sheet), security. Made-up data only.
const {makeBackend,openApp,waitIdle,writes}=require('./harness');
const assert=require('assert'),fs=require('fs'),path=require('path'),vm=require('vm'),crypto=require('crypto');
const APP=process.env.APP||path.join(__dirname,'..','index.html');
const GS=process.env.GS||path.join(path.dirname(APP),'apps-script','Code.gs');
const NOW=Date.now(),iso=d=>new Date(NOW-d*864e5).toISOString();
const items=[{id:1,prodNo:'',desc:'Suit',hsn:'540754',qty:1,unitPrice:1000,discType:'rs',disc:0}];
const bill=(o={})=>({id:'1',invNo:'INV-001',invDate:'2026-08-05',fy:'2026-27',grandTotal:1000,suitsTotal:1000,shipping:0,shippingCost:0,discount:0,isGST:false,isIntra:true,invoiceStatus:'Active',status:'Pending',isShipped:false,custName:'Buyer A',custPhone:'9000000011',custAddress:'Old road',custState:'Punjab',channel:'WhatsApp',dispatchMethod:'indiapost',notes:'call first',tracking:'EE123456785IN',payRefs:'111',itemsArr:items,invUpdatedAt:iso(5),...o});
const row=o=>{const b=bill(o),r={};Object.keys(b).forEach(k=>r[k]=k==='itemsArr'?JSON.stringify(b[k]):String(b[k]));return r;}; // the sheet answers text
async function start(seed={},be=makeBackend()){
  const p=await openApp(be,seed);p.be=be;await p.waitForTimeout(1200);await waitIdle(p,60000);
  await p.evaluate(()=>{checkReviewPopup=()=>{};checkFollowupPopup=()=>{};document.querySelectorAll('.modal-bg.open').forEach(x=>x.classList.remove('open'));});return p;
}
const tests=[],S=(n,f)=>tests.push([n,f]);
const A=(n,seed,f,mk)=>S(n,async()=>{const p=await start(seed(),mk?mk():undefined);try{await f(p);assert.deepEqual(p.errors,[]);}finally{await p.close2();}});

// 1. Newer bill from the sheet
A('1. Cleared fields and new totals reach this device; what the sheet lacks stays',()=>({vc_inv:[bill({localOnly:'keep'})],vc_last_sync_time:NOW-2*864e5}),async p=>{
  const i=await p.evaluate(()=>invoices[0]);
  for(const k of ['notes','tracking','custPhone','custAddress','payRefs'])assert.equal(i[k],'',k);
  assert.deepEqual([i.discount,i.grandTotal,i.custName,i.localOnly,i.itemsArr.length,i.fy,i.invDate,i.isGST],[100,900,'Buyer A','keep',1,'2026-27','2026-08-05',false]);
  assert.equal(writes(p.be).filter(w=>w.sheet==='Invoices').length,0,'nothing old is sent back');
},()=>{const be=makeBackend();be.sheets.Invoices=[row({notes:'',tracking:'',custPhone:'',custAddress:'',payRefs:'',discount:100,grandTotal:900,custName:'',itemsArr:[],fy:'Wed Jul 01 2026 00:00:00 GMT+0530',invDate:'Wed Aug 05 2026 00:00:00 GMT+0530 (India Standard Time)',invUpdatedAt:iso(1)})];return be;});
A('1. An older copy in the sheet never overwrites this device, and this device sends its own',()=>({vc_inv:[bill({notes:'new note',invUpdatedAt:iso(0.01)})],vc_last_sync_time:NOW-2*864e5}),async p=>{
  assert.equal(await p.evaluate(()=>invoices[0].notes),'new note');assert.equal(p.be.sheets.Invoices[0].notes,'new note');
},()=>{const be=makeBackend();be.sheets.Invoices=[row({notes:'',invUpdatedAt:iso(5)})];return be;});
A('1. Unit: types, blanks, delivered mark, payments, parcels, junk',()=>({}),async p=>{
  const r=await p.evaluate(b=>{const m=(l,r)=>_mergeNewerInvoice(JSON.parse(JSON.stringify(l)),r);
    const a=m({...b,deliveredManual:true,deliveredManualOn:'2026-08-09',payCash:500,cpnId:'C1',cpnAmt:50,parcels:[{a:1}],invoiceStatus:'Active',isShipped:true,status:'Shipped'},{id:'other',invUpdatedAt:'2026-12-01T00:00:00.000Z',deliveredManual:'false',deliveredManualOn:'',payCash:'250',cpnId:'',cpnAmt:'',parcels:'[{"b":2}]',invoiceStatus:'Cancelled',status:'Pending',isShipped:'false',grandTotal:'',discount:'',custState:'',srvUpdatedAt:'x','':'junk'});
    const c=m(b,{id:'1',status:'Shipped',isShipped:'',grandTotal:'abc',parcels:'not json',stockKeptOnVoid:'true'});
    return{a,c};},bill());
  const{a,c}=r;assert.deepEqual([a.id,a.deliveredManual,a.deliveredManualOn,a.payCash,a.cpnId,a.cpnAmt,a.parcels,a.invoiceStatus,a.isShipped,a.status,a.grandTotal,a.discount,a.custState,a.srvUpdatedAt,a['']],['1',false,'',250,'',0,[{b:2}],'Cancelled',false,'Pending',1000,0,'Punjab',undefined,undefined]);
  assert.deepEqual([c.isShipped,c.status,c.stockKeptOnVoid,c.notes],[true,'Shipped',true,'call first']);
});
// 2. Profit & Loss
A('2. A credit note after the last bill of the period counts; one outside the period does not',()=>({vc_inv:[bill()],vc_cn:[{id:'c1',cnNo:'CN1',refInvId:'1',cnDate:'2026-08-28',creditAmount:200,updatedAt:iso(3)},{id:'c2',cnNo:'CN2',refInvId:'1',cnDate:'2026-09-01',creditAmount:50,updatedAt:iso(3)}]}),async p=>{
  const r=await p.evaluate(()=>{const g=getDateRange;getDateRange=()=>({from:'2026-08-01',to:'2026-08-31'});const d=_plPeriodData('lastmonth','all');getDateRange=g;const e=document.createElement('div');e.id='pl-content';document.body.prepend(e);renderPLContent(d.inv,d.pur,d.opts);e.querySelectorAll('details').forEach(x=>{x.open=true});return{o:d.opts,t:e.innerText};});
  assert.deepEqual([r.o.from,r.o.to],['2026-08-01','2026-08-31']);assert.match(r.t,/₹800/);assert.ok(!/₹750/.test(r.t));
  assert.ok(await p.evaluate(()=>{const d=_plPeriodData('all','all');return d.opts.from==='2026-03-02'&&d.opts.to===today()}));
});
// 3. Deletions
const SUP=()=>({vc_sup:[{id:'s1',name:'Sup One',updatedAt:iso(9)},{id:'s2',name:'Sup Two',updatedAt:iso(9)}],vc_bills:[{id:'b1',supId:'s2',amount:100,payments:[],updatedAt:iso(9)}],vc_stxn:[{id:'t1',supplierId:'s2',type:'payment',amount:5,updatedAt:iso(9)}],vc_pur:[{id:'p1',date:'2026-08-01',amount:5,updatedAt:iso(9)}]});
A('3. Deleting here tells the other devices',SUP,async p=>{
  await p.evaluate(()=>{_doDeleteBill('b1');_doDeleteStxn('t1');_doDeletePurchase('p1');_doDeleteSupplier('s1');});await p.waitForTimeout(500);
  assert.deepEqual((p.be.sheets.DeletedIds||[]).map(x=>x.id).sort(),['bil:b1','pur:p1','stx:t1','sup:s1']);
  await p.evaluate(()=>syncAll(true));await waitIdle(p,60000);assert.deepEqual(await p.evaluate(()=>[suppliers.map(s=>s.id),bills.length,supplierTxns.length,purchases.length]),[['s2'],0,0,0]);
});
A('3. A deletion made elsewhere is applied here, also when the old row is still in the sheet; others stay',SUP,async p=>{
  assert.deepEqual(await p.evaluate(()=>[suppliers.map(s=>s.id),bills.length,supplierTxns.length,purchases.length]),[['s2'],0,0,0]);
  assert.ok(p.be.log.some(l=>l.action==='delete'&&l.sheet==='Suppliers'),'the left-over row is removed');
},()=>{const be=makeBackend();be.sheets.DeletedIds=['sup:s1','bil:b1','stx:t1','pur:p1'].map(id=>({id}));be.sheets.Suppliers=[{id:'s1',name:'Sup One',updatedAt:iso(1)},{id:'s2',name:'Sup Two',updatedAt:iso(9)}];return be;});
// 4. Colours
const STK=v=>()=>({vc_stk:[{prodNo:5,name:'Suit <b>x',qty:5,qtySold:0,qtyOriginal:5,cost:1,sellPrice:2,variants:v,updatedAt:iso(9)}]});
A('4. Deleting a colour asks first; Cancel changes nothing; then stock and sheet follow',STK([{id:'v1',label:'Red "<i>',qty:2,photos:[{id:'x',githubPath:'assets/products/5/v1/x_full.jpg',fullUrl:'https://raw.githubusercontent.com/x/x_full.jpg',thumbUrl:'https://raw.githubusercontent.com/x/x_thumb.jpg'}]},{id:'v2',label:'Blue',qty:3,photos:[]}]),async p=>{
  await p.evaluate(()=>{window.__del=[];deletePhotoFromGithub=async a=>{window.__del.push(a)};openInvEdit(5);deleteVariant('v1');});
  const t=await p.locator('body').innerText();assert.match(t,/Red "<i>/);assert.match(t,/1 photo will be deleted/);assert.match(t,/goes down by 2/);
  assert.deepEqual(await p.evaluate(()=>[inventory[0].variants.length,inventory[0].qty,__del.length]),[2,5,0],'nothing yet');
  await p.evaluate(()=>_doDeleteVariant(5,'v1'));await p.waitForTimeout(400);
  assert.deepEqual(await p.evaluate(()=>[inventory[0].variants.map(v=>v.id),inventory[0].qty,__del,document.getElementById('iem-qty').value]),[['v2'],3,['assets/products/5/v1/x_full.jpg'],'3']);
  const s=p.be.sheets.Inventory.find(x=>String(x.prodNo)==='5');assert.equal(String(s.qty),'3');assert.equal(JSON.parse(s.variants).length,1);
  await p.evaluate(()=>{_doDeleteVariant(5,'v2');_doDeleteVariant(5,'gone');_doDeleteVariant(99,'v2')});
  assert.deepEqual(await p.evaluate(()=>[inventory[0].variants.length,inventory[0].qty,document.getElementById('iem-qty').hasAttribute('readonly')]),[0,3,false],'last colour: the count stays and can be typed');
});
// 5. Sign-in (server)
function server(extra={}){
  const src=fs.readFileSync(GS,'utf8'),cache={},props={},mails=[],log=[];
  const sheet=(name,rows)=>({name,rows,getLastRow(){return this.rows.length},getLastColumn(){return Math.max(0,...this.rows.map(r=>r.length))},getMaxRows:()=>999,getMaxColumns:()=>60,insertRowsAfter(){},insertColumnsAfter(){},
    getDataRange(){return{getValues:()=>{const w=this.getLastColumn()||1;return(this.rows.length?this.rows:[['']]).map(r=>{r=r.slice();while(r.length<w)r.push('');return r})}}},
    getRange(r,c,n=1,m=1){return{getValues:()=>Array.from({length:n},(_,i)=>Array.from({length:m},(_,j)=>(this.rows[r-1+i]||[])[c-1+j]??'')),setValues:v=>v.forEach((x,i)=>{const R=this.rows[r-1+i]=this.rows[r-1+i]||[];x.forEach((y,j)=>R[c-1+j]=y)}),setNumberFormat(){}}},appendRow(r){this.rows.push(r)},deleteRow(i){this.rows.splice(i-1,1)}});
  const books={main:{AllowedEmails:sheet('AllowedEmails',[['email','note'],['owner@example.com','']]),Devices:sheet('Devices',[['tokenFingerprint','email','device','signedInAt','lastSeen']])},cat:{Catalogue:sheet('Catalogue',[['id','prodNo','name','inStock'],[226,226,'Old one','0']])}};
  const CATID=/CATALOGUE_SHEET_ID\s*=\s*'([^']+)'/.exec(src)[1];
  const book=b=>({getSheetByName:n=>b[n]||null,insertSheet:n=>b[n]=sheet(n,[]),deleteSheet:s=>{log.push('deleted '+s.name);delete b[s.name]},getSheets:()=>Object.values(b)});
  let trig=[{h:'nightPrintEmail'},{h:'weeklyBackup'}].map(t=>({getHandlerFunction:()=>t.h}));const lock={tryLock:()=>true,releaseLock(){}};
  const cx={console,Date,Logger:{log(){}},Utilities:{DigestAlgorithm:{SHA_256:1},Charset:{UTF_8:1},computeDigest:(a,s)=>[...crypto.createHash('sha256').update(String(s)).digest()],getUuid:()=>crypto.randomUUID(),formatDate:d=>d.toISOString().slice(0,10)},Session:{getScriptTimeZone:()=>'Asia/Kolkata'},
    CacheService:{getScriptCache:()=>({get:k=>cache[k]??null,put:(k,v)=>{cache[k]=v},remove:k=>{delete cache[k]}})},LockService:{getScriptLock:()=>lock},PropertiesService:{getScriptProperties:()=>({getProperty:k=>props[k]??null,setProperty:(k,v)=>{props[k]=v},deleteProperty:k=>delete props[k]})},
    SpreadsheetApp:{openById:id=>book(id===CATID?books.cat:books.main),flush(){}},ScriptApp:{getProjectTriggers:()=>trig,deleteTrigger:t=>{trig=trig.filter(x=>x!==t)}},MailApp:{sendEmail:(to,s,b)=>mails.push(/code is (\d{6})/.exec(b)[1]),getRemainingDailyQuota:()=>99},
    ContentService:{MimeType:{},createTextOutput:t=>({t,setMimeType(){return this}})}};
  Object.assign(cx,extra);vm.createContext(cx);vm.runInContext(src,cx);
  const get=q=>{const t=cx.doGet({parameter:{callback:'cb',...q}}).t;return JSON.parse(/^[\s\S]*?cb\((.*)\);?\s*$/s.exec(t)[1])};
  return{get,cx,cache,props,mails,books,log,sheet,trigs:()=>trig.map(t=>t.getHandlerFunction())};
}
const RID='a'.repeat(32),E='owner@example.com',wrong=c=>c==='000000'?'000001':'000000';
S('5. Wrong tries from elsewhere cannot block the real code',()=>{
  const s=server();s.get({action:'requestCode',email:E,rid:RID});assert.equal(s.mails.length,1);const code=s.mails[0];
  for(let i=0;i<40;i++)assert.ok(s.get({action:'verifyCode',email:E,code:wrong(code),rid:i%2?'b'.repeat(32):''}).error);
  assert.ok(s.get({action:'verifyCode',email:E,code,rid:'b'.repeat(32)}).error,'the right code from another device is refused');
  assert.ok(s.get({action:'verifyCode',email:E,code}).error,'and without the device mark');
  const r=s.get({action:'verifyCode',email:E,code,rid:RID,device:'Test'});assert.equal(r.ok,true);assert.match(r.token,/^[a-f0-9]{64}$/);
  assert.ok(s.get({action:'verifyCode',email:E,code,rid:RID}).error,'works once');
});
S('5. Guessing stays limited: 5 tries a code, 5 codes an hour, strangers get no code',()=>{
  const s=server();for(let k=0;k<9;k++){const rid=String(k).repeat(32);assert.deepEqual(s.get({action:'requestCode',email:E,rid}),{ok:true});}
  assert.equal(s.mails.length,5);const rid='0'.repeat(32),code=s.mails[0];
  for(let i=0;i<5;i++)assert.ok(s.get({action:'verifyCode',email:E,code:wrong(code),rid}).error);
  assert.ok(s.get({action:'verifyCode',email:E,code,rid}).error,'used up after 5');
  assert.deepEqual(s.get({action:'requestCode',email:'stranger@example.com',rid:RID}),{ok:true});assert.equal(s.mails.length,5);
});
S('5. An app from before this version still signs in; odd marks are harmless',()=>{
  const s=server();s.get({action:'requestCode',email:E});assert.equal(s.get({action:'verifyCode',email:E,code:s.mails[0]}).ok,true);
  for(const bad of ['__proto__','x'.repeat(5000),"'=1",'A'.repeat(32)]){const n=server();n.get({action:'requestCode',email:E,rid:bad});assert.equal(n.get({action:'verifyCode',email:E,code:n.mails[0],rid:bad}).ok,true);assert.ok(Object.keys(n.cache).every(k=>k.length<200));}
});
S('5. The app sends the same random mark with the request and the code',async()=>{
  const p=await start();
  try{const r=await p.evaluate(async()=>{const c=[];const o=_vcAuthCall;_vcAuthCall=async q=>{c.push(q);return q.action==='requestCode'?{ok:true}:{error:'no'}};document.getElementById('auth-email').value='a@b.co';await vcAuthSend(false);document.getElementById('auth-code').value='123456';await vcAuthVerify();await vcAuthSend(true);_vcAuthCall=o;return c.map(x=>x.rid)});
    assert.match(r[0],/^[a-f0-9]{32}$/);assert.equal(r[0],r[1]);assert.notEqual(r[2],r[0]);}finally{await p.close2();}
});
// 6. Very long bill
S('6. A bill over 7,500 characters reaches the sheet with every suit line; when POST fails it is kept for the next try',async()=>{
  const many=Array.from({length:60},(_,i)=>({...items[0],id:i+1,desc:'A long suit name number '+i+' with embroidery and dupatta'}));
  for(const postOk of [true,false]){
    const be=makeBackend({postOk,maxUrl:16000}),p=await start({vc_inv:[bill({itemsArr:many,invUpdatedAt:iso(0.01)})],vc_last_sync_time:NOW-864e5},be);
    try{const r=be.sheets.Invoices||[];
      if(postOk){assert.equal(JSON.parse(r[0].itemsArr).length,60);}
      else{assert.ok(!r.length||JSON.parse(r[0].itemsArr).length===60,'never saved without its lines');assert.ok(await p.evaluate(()=>JSON.stringify(localStorage.getItem('vc_sync_pending')||'').includes('1')));}
      assert.equal(await p.evaluate(()=>invoices[0].itemsArr.length),60);
    }finally{await p.close2();}
  }
});
// 8, 16, 17, 22. Tidy-up
function tidyServer(){
  const s=server(),tok='c'.repeat(64),fp=crypto.createHash('sha256').update(tok).digest('hex');
  s.tok=tok;s.books.main.Devices.rows.push([fp,E,'Me',"2026-11-01T00:00:00Z",'2026-11-02T00:00:00Z'],['f1',E,'Old phone','2026-11-01T00:00:00Z','2026-11-30T00:00:00Z'],['f2',E,'Phone','2026-11-01T00:00:00Z','2026-12-21T00:00:00Z'],['f3',E,'No date','','']);
  s.books.main.StitchCache=s.sheet('StitchCache',[['id']]);
  s.books.main.Inventory=s.sheet('Inventory',[['prodNo','name','fabric','qty','sellPrice','variants','updatedAt'],[253,'New name','Silk',2,800,'[]','2026-12-01T00:00:00Z'],[253,'Stale name','Silk',9,1,'[]','2026-08-01T00:00:00Z'],[268,'=EVIL()','',1,1995,'','2026-12-01T00:00:00Z'],[269,'Sold','',0,5,'[]',''],[274,'Colours','',1,5,'[{"id":"v"}]',''],[999,'Not asked','',5,5,'[]','']]);
  return s;
}
S('8, 16, 17, 22. The tidy-up does exactly what was agreed, once',()=>{
  const s=tidyServer();assert.equal(s.get({action:'readAll',t:s.tok}).ok,true);
  assert.deepEqual(s.trigs(),['weeklyBackup']);assert.ok(!s.books.main.StitchCache);assert.deepEqual(s.log,['deleted StitchCache']);
  assert.deepEqual(s.books.main.Devices.rows.slice(1).map(r=>r[2]),['Me','Phone','No date'],'this device, recent ones and undated ones stay');
  const h=s.books.cat.Catalogue.rows[0],c=s.books.cat.Catalogue.rows.slice(1).map(r=>Object.fromEntries(h.map((k,i)=>[k,r[i]])));
  assert.deepEqual(c.map(r=>String(r.prodNo)),['226','253','268']);assert.equal(c[1].name,'New name');assert.equal(c[1].sellPrice,800);assert.equal(c[2].name,"'=EVIL()",'a formula stays text');
  const st=JSON.parse(s.props.TIDY_V18);assert.deepEqual([st.nightEmail,st.stitchTab,st.oldDevices,st.catalogue,st.tries],['done','done','done','done',1]);
  s.books.main.Devices.rows.push(['f9',E,'x','','2026-11-01T00:00:00Z']);s.get({action:'readAll',t:s.tok});assert.equal(s.books.main.Devices.rows.length,5,'never again');
});
S('Tidy-up: needs sign-in, keeps a tab with rows, and a failing step never breaks the sync',()=>{
  const s=tidyServer();assert.ok(s.get({action:'readAll',t:'bad'}).authRequired);assert.equal(s.props.TIDY_V18,undefined);
  s.books.main.StitchCache.rows.push(['data']);delete s.books.cat.Catalogue;
  for(let i=0;i<8;i++)assert.equal(s.get({action:'readAll',t:s.tok}).ok,true);
  assert.ok(s.books.main.StitchCache);const st=JSON.parse(s.props.TIDY_V18);assert.equal(st.tries,5);assert.match(st.catalogue,/no id column/);assert.equal(st.oldDevices,'done');
});
S('16. The old night-print timer, if it still runs, only switches itself off',()=>{
  const src=fs.readFileSync(path.join(path.dirname(GS),'NightPrint.gs'),'utf8');let t=['nightPrintEmail','other'].map(h=>({getHandlerFunction:()=>h}));
  const cx={ScriptApp:{getProjectTriggers:()=>t,deleteTrigger:x=>{t=t.filter(y=>y!==x)}}};vm.createContext(cx);vm.runInContext(src+';nightPrintEmail()',cx);assert.deepEqual(t.map(x=>x.getHandlerFunction()),['other']);assert.ok(!/MailApp/.test(src));
});
(async()=>{let bad=0,i=0;const q=tests.filter(t=>!process.env.ONLY||t[0].includes(process.env.ONLY));
  await Promise.all([0,1,2].map(async()=>{while(i<q.length){const [n,f]=q[i++];try{await f();console.log('PASS',n);}catch(e){bad++;console.log('FAIL',n,'\n   ',String(e.stack).split('\n').slice(0,9).join(' | ').slice(0,700));}}}));
  console.log(q.length-bad+' passed, '+bad+' failed');process.exit(bad?1:0);})();
