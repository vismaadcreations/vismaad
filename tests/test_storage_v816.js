// v15.16.0: phone storage packed smaller (lsSet/lsGet), storage meter in Sync info, Home warning at 70%.
const {makeBackend,openApp,waitIdle}=require('./harness');const assert=require('assert');
const PH={width:390,height:844},SM={width:360,height:600},LP={width:1366,height:720};
const tests=[];const T=(n,f)=>tests.push({n,f});
const R=n=>Math.floor(Math.random()*n);
const bill=i=>({id:'I'+i,invNo:'VC-'+(1000+i),invDate:'2026-12-'+String(1+i%28).padStart(2,'0'),custName:['Simran Kaur','ਗੁਰਲੀਨ ਕੌਰ','Aman 😀','O\'Brien "x"'][i%4],phone:'98'+String(10000000+i),address:'House '+i+', Model Town, Ludhiana',itemsArr:[{id:1,prodNo:100+i%50,desc:'Unstitched Suit',hsn:'540754',qty:1,unitPrice:1500,costPrice:900,discType:'rs',discVal:''}],grandTotal:1500,shipping:0,updatedAt:'2026-12-01T00:00:00.000Z'});
const BILLS=n=>Array.from({length:n},(_,i)=>bill(i));
async function start(vp=PH,o={}){const be=makeBackend();if(o.sheetInv)be.sheets.Invoices=o.sheetInv.map(x=>Object.assign({},x,{itemsArr:JSON.stringify(x.itemsArr)}));
  const page=await openApp(be,o.seed||{},o.hooks||{});page.be=be;await page.setViewportSize(vp);await page.waitForTimeout(1200);await waitIdle(page,60000);return page}
const with_=(n,vp,o,f)=>T(n,async()=>{const p=await start(vp,o);try{await f(p);assert.deepEqual(p.errors,[])}finally{await p.close2()}});
const raw=(p,k)=>p.evaluate(k=>localStorage.getItem(k),k);

// ── unit: packing ──
with_('packing gives back exactly what went in: Punjabi, emoji, quotes, empty, long, random',PH,{},async p=>{const bad=await p.evaluate(()=>{const r=n=>Math.floor(Math.random()*n);let bad=[];
  const xs=['','a','aa','ab',' ','\u0000','😀😀😀','ਗੁਰਲੀਨ ਕੌਰ'.repeat(200),'x'.repeat(200000),'"\\\'<>&',JSON.stringify({a:[1,2,{b:'c'}]})];
  for(let k=0;k<200;k++)xs.push(Array.from({length:r(5000)},()=>String.fromCharCode(r(3)?32+r(90):r(65536))).join(''));
  xs.forEach((s,i)=>{if(_vcLzD(_vcLzC(s))!==s)bad.push(i);});return bad});assert.deepEqual(bad,[])});
with_('a big list is stored packed, at least 3 times smaller, and reads back the same',PH,{},async p=>{const r=await p.evaluate(()=>{const v=Array.from({length:800},(_,i)=>({id:'x'+i,custName:'Simran Kaur '+i,address:'House '+i+', Model Town',items:[{prodNo:i%40,unitPrice:1500}]}));
  lsSet('vc_test_big',v);const s=localStorage.getItem('vc_test_big');return{packed:s.startsWith(VC_PACK_MARK),ratio:JSON.stringify(v).length/s.length,same:JSON.stringify(lsGet('vc_test_big',null))===JSON.stringify(v)}});
  assert.ok(r.packed);assert.ok(r.ratio>=3,r.ratio);assert.ok(r.same)});
with_('small values stay plain text',PH,{},async p=>{await p.evaluate(()=>lsSet('vc_test_small',{a:1}));assert.equal(await raw(p,'vc_test_small'),'{"a":1}');assert.ok(!(await raw(p,'vc_s')).startsWith('\u0002'))});
with_('lists read directly elsewhere are never packed (retry list, customer tabs, sign-in, logo)',PH,{},async p=>{const r=await p.evaluate(()=>{const big=Array.from({length:3000},(_,i)=>({s:'Invoices',k:'I'+i,l:'Bill '+i}));
  ['vc_sync_pending','vc_cust_tabs','vc_logo','vc_bk_status','vc_part_seen'].forEach(k=>lsSet(k,k==='vc_logo'?'data:image/png;base64,'+'A'.repeat(60000):big));
  return['vc_sync_pending','vc_cust_tabs','vc_logo','vc_bk_status','vc_part_seen'].map(k=>localStorage.getItem(k).startsWith(VC_PACK_MARK))});assert.deepEqual(r,[false,false,false,false,false])});
with_('if a packed copy does not read back the same, it is stored plain',PH,{},async p=>{const r=await p.evaluate(()=>{const o=_vcLzD;window._vcLzD=s=>'broken';try{lsSet('vc_test_big',Array.from({length:900},(_,i)=>({i,n:'name '+i})));}finally{window._vcLzD=o;}
  const s=localStorage.getItem('vc_test_big');return{plain:s.startsWith('['),n:lsGet('vc_test_big',[]).length}});assert.ok(r.plain);assert.equal(r.n,900)});
with_('damaged packed data: default comes back, no crash',PH,{},async p=>{const r=await p.evaluate(()=>{localStorage.setItem('vc_test_bad',VC_PACK_MARK+'\u4e00\u4e01garbage');localStorage.setItem('vc_test_bad2',VC_PACK_MARK);return[lsGet('vc_test_bad','D'),lsGet('vc_test_bad2','D')]});assert.deepEqual(r,['D','D'])});
with_('storage full: the same warning as before, nothing thrown',PH,{},async p=>{const r=await p.evaluate(()=>{const o=Storage.prototype.setItem;Storage.prototype.setItem=function(){const e=new Error('full');e.name='QuotaExceededError';throw e};let ok=true;try{lsSet('vc_test_big',Array.from({length:900},(_,i)=>({i})));}catch(e){ok=false}finally{Storage.prototype.setItem=o}return ok});
  assert.ok(r);await p.waitForTimeout(200);assert.match(await p.innerText('#toast').catch(()=>''),/Storage full|full/i)});

// ── integration ──
with_('old plain data is packed on start, every bill still there, and survives a reload',PH,{seed:{vc_inv:BILLS(1500)},sheetInv:BILLS(1500)},async p=>{await p.waitForFunction(()=>(localStorage.getItem('vc_inv')||'').startsWith(VC_PACK_MARK),null,{timeout:15000});
  assert.equal(await p.evaluate(()=>invoices.length),1500);await p.reload();await p.waitForTimeout(1500);await waitIdle(p,60000);
  assert.equal(await p.evaluate(()=>invoices.length),1500);assert.equal(await p.evaluate(()=>invoices.find(i=>i.id==='I1').custName),'ਗੁਰਲੀਨ ਕੌਰ');assert.equal(await p.evaluate(()=>invoices.find(i=>i.id==='I3').custName),'O\'Brien "x"')});
with_('a new bill saved after packing is kept after a reload',PH,{seed:{vc_inv:BILLS(300)},sheetInv:BILLS(300)},async p=>{await p.evaluate(()=>{invoices.push({id:'NEW1',invNo:'VC-9999',invDate:'2026-12-23',custName:'Fresh',itemsArr:[],grandTotal:100,updatedAt:new Date().toISOString()});save();});
  await p.reload();await p.waitForTimeout(1500);assert.ok(await p.evaluate(()=>invoices.some(i=>i.id==='NEW1')))});
with_('Sync info shows phone storage used, of about 5 MB, and what packing saved',PH,{seed:{vc_inv:BILLS(600)},sheetInv:BILLS(600)},async p=>{await p.waitForFunction(()=>(localStorage.getItem('vc_inv')||'').startsWith(VC_PACK_MARK),null,{timeout:15000});
  await p.evaluate(()=>{showPage('more',document.getElementById('bnav-more'));renderSyncInfo();});const t=await p.innerText('#sync-info-rows');assert.match(t,/Phone storage/);assert.match(t,/of about 5 MB/);assert.match(t,/\d+%/);assert.match(t,/Packing saves/)});
with_('Home: no warning under 70%; a warning at 70% or more',PH,{},async p=>{assert.ok(!await p.isVisible('#vc-st-warn'));
  await p.evaluate(()=>{VC_ST_LIMIT=Math.ceil(vcStorageUse().used/0.75);vcStorageWarn();});assert.ok(await p.isVisible('#vc-st-warn'));const t=await p.innerText('#vc-st-warn');assert.match(t,/7\d%|8\d%/);assert.match(t,/storage/i)});
with_('the meter counts what is really stored',PH,{},async p=>{const r=await p.evaluate(()=>{let n=0;for(let i=0;i<localStorage.length;i++){const k=localStorage.key(i);n+=(k.length+(localStorage.getItem(k)||'').length)*2;}return[n,vcStorageUse().used]});assert.equal(r[0],r[1])});
for(const [nm,vp] of [['small phone',SM],['laptop',LP]])with_('warning and meter fit a '+nm,vp,{},async p=>{await p.evaluate(()=>{VC_ST_LIMIT=Math.ceil(vcStorageUse().used/0.9);vcStorageWarn();});
  assert.ok(await p.evaluate(()=>{const e=document.getElementById('vc-st-warn');return e.getBoundingClientRect().right<=innerWidth+1&&e.scrollWidth<=e.clientWidth+1}))});

(async()=>{const only=process.env.ONLY;let pass=0,fail=0;for(const t of tests){if(only&&!t.n.includes(only))continue;try{await t.f();pass++;console.log('PASS',t.n)}catch(e){fail++;console.log('FAIL',t.n,'\n   ',String(e.message).split('\n').slice(0,4).join('\n    '))}}
  console.log(`\n${pass} passed, ${fail} failed`);process.exit(fail?1:0)})();
