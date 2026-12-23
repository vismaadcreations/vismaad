// v15.11.0: speed fixes and clean-up: phone matching remembered, Sales draws what is on screen, version read, unused code gone, credit notes still work.
const {makeBackend,openApp,waitIdle}=require('./harness');const assert=require('assert'),fs=require('fs'),path=require('path');
const APP=process.env.APP||require('path').join(__dirname,'..','index.html'),ROOT=path.dirname(APP),SRC=fs.readFileSync(APP,'utf8');
const NOW=Date.now(),D=n=>new Date(NOW-n*864e5).toISOString().slice(0,10),iso=n=>new Date(NOW-n*864e5).toISOString();
const bills=n=>Array.from({length:n},(_,i)=>({id:'I'+i,invNo:'INV/2026-27/'+String(n-i).padStart(3,'0'),invDate:D(1+i*0.4|0),grandTotal:1050,shipping:0,shippingCost:0,discount:0,isGST:true,invoiceStatus:'Active',status:'Shipped',isShipped:true,custName:'Buyer '+i,custPhone:String(9800000000+i),custState:'Punjab',channel:'WhatsApp',dispatchMethod:'indiapost',tracking:i%3?'EE'+(400000000+i)+'IN':'',itemsSummary:i%5?'Cotton suit':'Very long suit name '.repeat(12),itemsArr:[{id:1,prodNo:'',desc:'Suit',hsn:'540754',qty:1,unitPrice:1050,discType:'rs',disc:0}],invUpdatedAt:iso(2)}));
async function start(n=12,vp={width:390,height:844}){const be=makeBackend(),I=bills(n);be.sheets.Invoices=I.map(x=>({...x}));const p=await openApp(be,{vc_inv:I});p.be=be;await p.setViewportSize(vp);await p.waitForTimeout(1300);await waitIdle(p,60000);
 await p.evaluate(()=>{checkReviewPopup=()=>{};checkFollowupPopup=()=>{};document.querySelectorAll('.modal-bg.open').forEach(x=>x.classList.remove('open'));showPage('sales',document.getElementById('bnav-sales'))});return p}
const tests=[];const T=(n,f,...a)=>tests.push([n,async()=>{const p=await start(...a);try{await f(p);assert.deepEqual(p.errors,[])}finally{await p.close2()}}]);
const S=(n,f)=>tests.push([n,async()=>f()]);
T('Unit: phoneKey gives the same answers as before, first and second time, for every way of writing a number',async p=>{
 const r=await p.evaluate(()=>{const c=[['9876543210','9876543210'],['+91 98765 43210','9876543210'],['09876543210','9876543210'],['0091-98765-43210','9876543210'],['91 98765 43210','9876543210'],['+91 (0) 98765 43210','9876543210'],[9876543210,'9876543210'],[919876543210,'9876543210'],['+1 202 555 0143','12025550143'],['12345','12345'],['',''],[null,''],[undefined,''],[0,'0'],['abc',''],['__proto__',''],['constructor','']];
  return c.map(([a,b])=>[phoneKey(a),phoneKey(a),b])});r.forEach(([a,b,w])=>{assert.equal(a,w);assert.equal(b,w)})});
T('Phone matching: 300 bills x 1,500 log rows work each number out once; memory stays bounded',async p=>{
 const r=await p.evaluate(()=>{const o=String.prototype.replace;let n=0;const nums=Array.from({length:300},(_,i)=>'+91 '+(9700000000+i)),log=Array.from({length:1500},(_,i)=>String(9600000000+i));
  String.prototype.replace=function(a){if(String(a)==='/\\D/g')n++;return o.apply(this,arguments)};let hit=0;try{nums.forEach(x=>log.forEach(l=>{if(_phEq(l,x))hit++}))}finally{String.prototype.replace=o}
  for(let i=0;i<20000;i++)phoneKey('x'+i);return{n,hit,size:_phKeyMem.size,ok:phoneKey('+91 97000 00001')}});
 assert.equal(r.hit,0);assert.ok(r.n<=2000,'worked out '+r.n);assert.ok(r.size<=5000);assert.equal(r.ok,'9700000001')});
for(const vp of [{width:390,height:844},{width:1366,height:760}]){
 T('Sales '+vp.width+': far bills are not drawn until needed, all are listed, search and select all still cover every bill',async p=>{
  assert.equal(await p.locator('#sales-list>.card').count(),300);
  const v=await p.evaluate(()=>[...document.querySelectorAll('#sales-list>.card')].filter(c=>c.querySelector('.sc-id').checkVisibility({contentVisibilityAuto:true})).length);assert.ok(v>1&&v<60,'drawn '+v);
  await p.evaluate(()=>{document.getElementById('sales-search').value='buyer 299';renderSales()});assert.equal(await p.locator('#sales-list>.card').count(),1);assert.match(await p.locator('#sales-list>.card').innerText(),/Buyer 299/);
  await p.evaluate(()=>{document.getElementById('sales-search').value='';renderSales()});assert.match(await p.locator('#sel-count').innerText(),/300/)},300,vp);
 T('Sales '+vp.width+': a sync redraw keeps the bill you are looking at in place',async p=>{
  const r=await p.evaluate(async()=>{const sa=document.getElementById('scroll-area'),w=()=>new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)));
   for(let i=0;i<40;i++){sa.scrollTop+=500;await w()}
   const top=()=>{const y=sa.getBoundingClientRect().top;const c=[...document.querySelectorAll('#sales-list>.card')].find(c=>c.getBoundingClientRect().bottom>y+5);return[c.querySelector('.sc-id').textContent.trim().slice(0,20),Math.round(c.getBoundingClientRect().top)]};
   const a=top();renderSales();await w();return[a,top()]});assert.equal(r[0][0],r[1][0]);assert.ok(Math.abs(r[0][1]-r[1][1])<=4,JSON.stringify(r))},300,vp);
}
T('Header shows the version and date from the notes at the top; update check knows its own version',async p=>{
 const v=SRC.match(/APP: Vismaad Creations (v[\d.]+)/)[1],d=SRC.match(/LAST_CHANGE: (\S+)/)[1];const r=await p.evaluate(()=>[document.getElementById('hdr-version').textContent,_VC_SELF_VER]);assert.ok(r[0].includes(v)&&r[0].includes(d),r[0]);assert.equal(r[1],v)});
T('Credit note: issue, number, limit, inside its bill, sheet, print, backup of the hidden box not needed',async p=>{
 await p.evaluate(()=>{window.__pr=[];window.vcPrint=n=>{window.__pr.push(n)};editInvoiceByIdx(0)});await p.evaluate(()=>openCreditNoteFromEdit());
 await p.selectOption('#cn-reason','Return');await p.fill('#cn-amount','5000');await p.evaluate(()=>saveCreditNote());assert.equal(await p.evaluate(()=>creditNotes.length),0);
 await p.fill('#cn-amount','500');await p.evaluate(()=>saveCreditNote());await p.waitForTimeout(600);
 const c=await p.evaluate(()=>creditNotes[0]);assert.match(c.cnNo,/^CN\/\d{4}-\d{2}\/001$/);assert.equal(c.creditAmount,500);assert.ok(Math.abs(c.gstReversed-23.81)<0.02,c.gstReversed);
 assert.equal(p.be.sheets.CreditNotes.length,1);assert.ok((await p.locator('#sales-list>.card').first().innerText()).includes(c.cnNo));
 await p.evaluate(()=>printCreditNote(creditNotes[0]));assert.match(await p.locator('#print-area').innerHTML(),/Credit Note/);assert.equal(await p.evaluate(()=>__pr.length),1)});
T('Bill menu and bulk menu still open with the newer choices',async p=>{
 await p.locator('.ui-morebtn').first().click();let t=await p.locator('.ui-sheet').innerText();for(const w of ['Print Label','Status','Issue Debit Note'])assert.ok(t.includes(w),w);
 await p.evaluate(()=>{document.getElementById('ui-sheet-bg').remove();document.querySelector('.sale-cb').click();uiBulkMore(document.body)});t=await p.locator('.ui-sheet').innerText();assert.match(t,/1 selected/);assert.match(t,/Address-only labels/)});
T('Settings still load and save without the old hidden box',async p=>{
 const r=await p.evaluate(()=>{loadSettings();const a=document.getElementById('ms-address').value;document.getElementById('ms-address').value='New Street 5';document.getElementById('ms-phone').value='9999911111';saveSettings();return[a,S.address,S.phone]});assert.deepEqual(r,['Addr 1','New Street 5','9999911111'])});
S('Unused code is gone from the app',()=>{const code=SRC.slice(SRC.indexOf('-->'));
 for(const f of ['labelLines','cpnUsable','gsClearSheet','refreshCurrentPage','buildProdNameOptions','lookupProductByName','_foldSuitDisc','printInvoiceByIdx','normalisePhone','setReligionOverride','logMsgAR','getDeliveredInvNos','sendAllVisibleAR','sendAllVisible','_gpScale','vcCpnToday','_vcCpnByCodeMsg','vcFormCpnOff','vcFormCpnOn','vcFormCpnReact','vcFormCpnCode','vcTakeCpnOff','vcTakeCpnOn','vcTakeCpnReact','vcTakeCpnCode','CAT_SHEET_SCRIPT_URL','_vcCpnPromptShown'])assert.ok(!new RegExp('\\b'+f+'\\b').test(code),f);
 for(const x of ['settings-bar-card','cn-section','id="s-gstin"','clearSheet','vc_migration_v14_10'])assert.ok(!code.includes(x),x);assert.equal((code.match(/uiInvMenu\s*=\s*function|function uiInvMenu/g)||[]).length,1);assert.equal((code.match(/uiBulkMore\s*=\s*function|function uiBulkMore/g)||[]).length,1);assert.ok(!fs.existsSync(ROOT+'/print.pdf'))});
S('Code.gs: "clear a whole sheet" is refused, reading and writing still allowed',()=>{const g=fs.readFileSync(ROOT+'/apps-script/Code.gs','utf8');const f=g.slice(g.indexOf('function mainAction'),g.indexOf('// ── JSONP / JSON response'));
 const run=new Function('withLock','clearSheet','readSheet','writeSheet','isPrivateTab','a','s','p',f+';return mainAction(a,s,p)');let cleared=0;const go=(a,p={})=>run(x=>x(),()=>{cleared++;return{ok:true}},()=>({rows:[]}),()=>({ok:true}),()=>false,a,'Invoices',p);
 assert.match(go('clearSheet').error||'',/Unknown action/);assert.equal(cleared,0);assert.deepEqual(go('read'),{rows:[]});assert.deepEqual(go('write',{data:'{}'}),{ok:true});assert.ok(!/clearSheet/.test(g.slice(g.indexOf('const SHEET_ID'))))});
(async()=>{let bad=0,i=0;const only=process.env.ONLY;const q=tests.filter(t=>!only||t[0].includes(only));await Promise.all([0,1,2].map(async()=>{while(i<q.length){const [n,f]=q[i++];try{await f();console.log('PASS',n)}catch(e){bad++;console.log('FAIL',n,'\n   ',String(e.message).split('\n').slice(0,4).join(' '))}}}));console.log(q.length-bad+'/'+q.length+' passed');process.exit(bad?1:0)})();
