// v15.50.0 + Code.gs v19: tracking link with the customer's name. App, sheet script and page. Made-up data only.
const {makeBackend,openApp,waitIdle}=require('./harness');
const {chromium}=require('/opt/node22/lib/node_modules/playwright');
const assert=require('assert'),fs=require('fs'),vm=require('vm'),path=require('path'),http=require('http'),crypto=require('crypto');
const ROOT=path.join(__dirname,'..'),KEY='ab'.repeat(24),SITE='https://vismaadcreations.github.io/?';
let ok=0,bad=0;const T=async(n,f)=>{try{await f();ok++;console.log('PASS',n)}catch(e){bad++;console.log('FAIL',n,String(e.stack||e).slice(0,700))}};
const NOW=Date.now(),day=n=>new Date(NOW+330*6e4-n*864e5).toISOString().slice(0,10),T0=new Date(NOW-36e5).toISOString();
const inv=(id,name,x)=>Object.assign({id,invNo:'VC/'+id,invDate:day(5),isGST:true,grandTotal:2100,custName:name,custWhatsapp:'9876543210',dispatchMethod:'indiapost',dispatchDate:day(3),tracking:'CP11111111'+String(id).slice(-1)+'IN',invoiceStatus:'Active',itemsArr:[{id:1,desc:'Suit',qty:1,unitPrice:2100,costPrice:900}],updatedAt:T0,invUpdatedAt:T0},x||{});

async function app(invs,seed,f){
  const be=makeBackend(),g=be.handleGet;be.handleGet=u=>{const p=new URL(u).searchParams;return p.get('action')==='linkKey'?{status:200,body:p.get('callback')+'({"error":"x"})'}:g(u)};
  be.sheets.Invoices=invs.map(x=>({...x}));const page=await openApp(be,Object.assign({vc_inv:invs,vc_link_key:KEY},seed||{}));
  try{await page.waitForTimeout(1500);await waitIdle(page,60000);await page.evaluate(()=>{window._o=[];window.open=u=>{window._o.push(u);return{}}});await f(page,be);assert.deepEqual(page.errors,[])}finally{await page.close2()}}
const link=(p,id)=>p.evaluate(i=>vcTrackLink(invoices.find(x=>String(x.id)===i)),id);

// the sheet script with fake Google services
const src=fs.readFileSync(process.env.GS||path.join(ROOT,'apps-script','Code.gs'),'utf8');
function gs(invs,trk){
  const tab=rows=>{const h=[...new Set(rows.flatMap(r=>Object.keys(r)))];return[h,...rows.map(r=>h.map(k=>r[k]===undefined?'':r[k]))]};
  const sheets={Invoices:tab(invs),Tracking:tab(trk),Coupons:tab([{id:'harpreet',code:'VC-50-ABCD',amount:50,status:'active'}])},cache={};
  const c={console,Date,Utilities:{formatDate:d=>new Date(d.getTime()+330*6e4).toISOString().slice(0,10),DigestAlgorithm:{},Charset:{},computeDigest:(a,s)=>[...crypto.createHash('sha256').update(s,'utf8').digest()].map(b=>b>127?b-256:b)},Session:{getScriptTimeZone:()=>'Asia/Kolkata'},
    PropertiesService:{getScriptProperties:()=>({getProperty:k=>k==='LINK_SECRET'?KEY:null,setProperty(){}})},CacheService:{getScriptCache:()=>({get:k=>cache[k]||null,put(k,v){cache[k]=v}})},
    SpreadsheetApp:{openById:()=>({getSheetByName:n=>{const g=sheets[n];return g&&{getLastRow:()=>g.length,getLastColumn:()=>g[0].length,getRange:(r,k,nr=1,nc=1)=>({getValues:()=>g.slice(r-1,r-1+nr).map(x=>x.slice(k-1,k-1+nc))})}}})},
    ContentService:{MimeType:{},createTextOutput:t=>({text:t,setMimeType(){return this}})},Logger:{log(){}}};
  vm.createContext(c);vm.runInContext(src,c);return p=>c.doGet({parameter:p}).text}
const R=(id,n,x)=>Object.assign({id,custName:'Mrs. Harpreet Kaur',custPhone:'9876543210',custAddress:'12 Mall Road',invNo:'VC/9',grandTotal:4321,tracking:'CP123456789IN',dispatchDate:day(3),dispatchMethod:'indiapost',invoiceStatus:'Active',trkName:n},x||{});
const TR=(id,x)=>Object.assign({id,status:'In Transit',bookedOn:day(3),destination:'Ludhiana HO',scans:'[]'},x||{});

(async()=>{
await T('App: first is the plain name, then 2, 3; the same bill keeps its name',()=>app([inv('1','Harpreet Singh'),inv('2','Mrs. Harpreet Kaur'),inv('3','HARPREET'),inv('4','Harpreetinder')],{},async p=>{
  assert.equal(await link(p,'1'),SITE+'harpreet');assert.equal(await link(p,'2'),SITE+'harpreet2');assert.equal(await link(p,'3'),SITE+'harpreet3');assert.equal(await link(p,'1'),SITE+'harpreet');assert.equal(await link(p,'4'),SITE+'harpreetinder')}));
await T('App: titles, initials, accents, Punjabi, markup, digits and very long names give a safe word',()=>app([],{},async p=>{
  const r=await p.evaluate(()=>['S. Simran Bedi','S.Simran','A. K. Sharma','Zoë','ਹਰਪ੍ਰੀਤ','','<img src=x>','9876','Dr','x'.repeat(60),null].map(_vcNameWord));
  assert.deepEqual(r.slice(0,6),['simran','simran','sharma','zoe','parcel','parcel']);for(const w of r)assert.match(w,/^[a-z]{1,20}$/)}));
await T('App: a deleted middle number is not reused; the same name on two bills is parted at the next message',()=>app([inv('1','Asha',{trkName:'n-asha'}),inv('2','Asha',{trkName:'n-asha7'}),inv('3','Asha'),inv('4','Asha',{trkName:'n-asha'})],{},async p=>{
  assert.equal(await link(p,'3'),SITE+'asha8');assert.equal(await link(p,'4'),SITE+'asha9');assert.equal(await link(p,'1'),SITE+'asha')}));
await T('App: sending saves the name on the bill in the sheet, once; renaming the customer keeps the link',()=>app([inv('1','Asha Rani')],{},async(p,be)=>{
  await p.evaluate(()=>{openShareModal(invoices[0]);shareTrackingWhatsApp()});await p.waitForTimeout(1500);await waitIdle(p);
  assert(new URL(await p.evaluate(()=>_o[0])).searchParams.get('text').includes('\nTrack here: '+SITE+'asha\n'));
  assert.equal(be.sheets.Invoices.find(x=>x.id==='1').trkName,'n-asha');
  await p.evaluate(()=>{invoices[0].custName='Meena'});assert.equal(await link(p,'1'),SITE+'asha')}));
await T('App: a newer bill from a device without the name does not wipe it',()=>app([inv('1','Asha',{trkName:'n-asha'})],{},async p=>{
  assert.equal(await p.evaluate(()=>{const l={...invoices[0]};_mergeNewerInvoice(l,{id:'1',custName:'Asha',trkName:'',invUpdatedAt:new Date().toISOString()});return l.trkName}),'n-asha')}));
await T('App: a device without the link key gives no link and makes no name',()=>app([inv('1','Asha')],{vc_link_key:''},async p=>{assert.equal(await link(p,'1'),'');assert.equal(await p.evaluate(()=>invoices[0].trkName),undefined)}));

const S=gs([R('1','n-harpreet'),R('2','n-harpreet2',{tracking:'7D123456789, CP123456780IN'}),R('3','n-asha'),R('4','n-asha'),R('5','n-gone',{invoiceStatus:'Cancelled'}),R('6',''),
  R('7','n-old',{tracking:'CP000000001IN'}),R('8','n-recent',{tracking:'CP000000002IN'}),R('9','n-half',{tracking:'CP000000001IN, CP123456789IN'}),R('10','n-hand',{deliveredManual:'TRUE',deliveredManualOn:day(40)})],
  [TR('CP123456789IN'),TR('CP000000001IN',{status:'Delivered',deliveredOn:day(32)}),TR('CP000000002IN',{status:'Delivered',deliveredOn:day(30)})]);
const q=(k,a)=>JSON.parse(S({action:a||'track',k}));
await T('Sheet: a name opens its own bill, the same as its signed link',()=>{const r=q('harpreet');assert.equal(r.ok,true);assert.equal(r.name,'Harpreet');assert.equal(r.parcels[0].no,'CP123456789IN');assert.deepEqual(q('harpreet2').parcels.map(p=>p.no),['7D123456789','CP123456780IN']);const k='1.'+crypto.createHash('sha256').update('link:'+KEY+':t:1').digest('hex').slice(0,16);assert.deepEqual(q(k),r)});
await T('Sheet: never phone, address, bill number, amount or surname',()=>{const t=S({action:'track',k:'harpreet'})+S({action:'track',k:'harpreet2'});for(const x of['98765','Mall','VC/9','4321','Kaur'])assert(!t.includes(x),x)});
await T('Sheet: same name on two bills, unknown, blank and odd names are refused',()=>{for(const k of['asha','nobody','harpreet3','n-harpreet','harpreet02','harpreet0','HARPREET','=1+1','','a'.repeat(21),"harpreet'",'__proto__','constructor',undefined,['harpreet']])assert.deepEqual(q(k),{ok:false,state:'notfound'},String(k))});
await T('Sheet: stays open long after delivery; a cancelled bill is closed',()=>{for(const k of['old','hand','recent','half'])assert.equal(q(k).ok,true,k);assert.equal(q('gone').state,'closed')});
await T('Sheet: a coupon never opens by name',()=>assert.equal(q('harpreet','gift').state,'notfound'));
await T('Sheet: before the first name is saved nothing breaks',()=>{const x=R('1','');delete x.trkName;assert.equal(JSON.parse(gs([x],[TR('A')])({action:'track',k:'harpreet'})).state,'notfound')});

// the page, at the root and with its files under /vismaad/
const HOME=process.env.HOME_PAGE||'/home/user/vismaadcreations.github.io/index.html';
if(!fs.existsSync(HOME))console.log('SKIP the page tests: vismaadcreations.github.io is not here');else{
const MT={html:'text/html',js:'application/javascript',jpg:'image/jpeg',png:'image/png'};
const srv=http.createServer((r,a)=>{const u=decodeURIComponent(r.url.split('?')[0]);const f=u==='/'?HOME:u.startsWith('/vismaad/')?path.join(ROOT,u.slice(9)):'';fs.readFile(f+(f.endsWith('/')?'index.html':''),(e,d)=>{a.writeHead(e?404:200,{'Content-Type':MT[f.split('.').pop()]||'text/html'});a.end(d)})});
await new Promise(r=>srv.listen(0,r));const base='http://127.0.0.1:'+srv.address().port,br=await chromium.launch({args:['--use-gl=swiftshader','--enable-webgl','--ignore-gpu-blocklist']});
const page=async(url,ans,f,w=390)=>{const c=await br.newContext({viewport:{width:w,height:844},deviceScaleFactor:process.env.SHOT?2:1});const p=await c.newPage(),errs=[],asks=[];
  p.on('pageerror',e=>errs.push(e.message));p.on('console',m=>{if(/Content Security|Uncaught/.test(m.text()))errs.push(m.text())});p.on('response',r=>{if(r.url().startsWith(base)&&r.status()===404)errs.push('missing '+r.url())});
  if(!process.env.SHOT)await p.route(/fonts\.g/,r=>r.abort());
  await p.route(/script\.google\.com/,r=>{const s=new URL(r.request().url()).searchParams;asks.push(s.get('k'));r.fulfill({contentType:'application/javascript',body:s.get('callback')+'('+JSON.stringify(ans)+')'})});
  try{await p.goto(base+url);await p.waitForFunction(()=>!/…/.test(document.getElementById('title').textContent));await f(p,asks,()=>p.evaluate(()=>document.body.innerText));assert.deepEqual(errs,[]);assert(await p.evaluate(()=>document.documentElement.scrollWidth<=innerWidth),'sideways')}finally{await c.close()}};
const A=q('harpreet');
for(const w of[360,820,1280])await T('Page at '+w+' px: parcel, box, number',()=>page('/?harpreet',A,async(p,asks,t)=>{const x=await t();assert.match(x,/Harpreet, your suit is on its way/);assert.match(x,/India Post · CP123456789IN/);assert.equal(await p.locator('.copy').count(),1);assert.equal(await p.locator('a.btn').getAttribute('href'),'https://www.indiapost.gov.in/');assert.deepEqual(asks,['harpreet']);await p.waitForSelector('#stage canvas.on',{timeout:60000});if(process.env.SHOT){await p.waitForTimeout(6000);await p.screenshot({path:process.env.SHOT+'/name-'+w+'.png'})}},w));
await T('Page: capitals, a full stop and text added by apps still open it',async()=>{for(const u of['/?Harpreet2','/?harpreet2.','/?harpreet2=','/?harpreet2&fbclid=abc'])await page(u,A,async(p,asks)=>assert.deepEqual(asks,['harpreet2']))});
await T('Page: no name, odd names and markup never ask the sheet',async()=>{for(const u of['/','/?harpreet0','/?<img src=x onerror=alert(1)>','/?../../x'])await page(u,A,async(p,asks,t)=>{assert.deepEqual(asks,[]);assert.match(await t(),/could not find/)})});
await br.close();srv.close()}
console.log(ok+' passed, '+bad+' failed');process.exit(bad?1:0)})().catch(e=>{console.log('FAIL',e);process.exit(1)});
