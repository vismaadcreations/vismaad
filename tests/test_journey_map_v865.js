// v15.65.0 + Code.gs v20 + tracking page v1.3.0: expected dates from past parcels, where a parcel starts, journey map. Made-up data only.
const {makeBackend,openApp,waitIdle}=require('./harness');
const {chromium}=require('/opt/node22/lib/node_modules/playwright');
const assert=require('assert'),fs=require('fs'),vm=require('vm'),path=require('path'),http=require('http'),crypto=require('crypto');
const ROOT=path.join(__dirname,'..'),KEY='ab'.repeat(24);
let ok=0,bad=0;const T=async(n,f)=>{try{await f();ok++;console.log('PASS',n)}catch(e){bad++;console.log('FAIL',n,String(e.stack||e).slice(0,900))}};
const NOW=Date.now(),day=n=>new Date(NOW+330*6e4-n*864e5).toISOString().slice(0,10),T0=new Date(NOW-36e5).toISOString();
const own={id:1,desc:'Suit',qty:1,unitPrice:2100,costPrice:900},ds=(s='sup1')=>({id:2,desc:'DS suit',qty:1,unitPrice:2100,costPrice:900,dsSupId:s});
const inv=(id,x)=>Object.assign({id:String(id),invNo:'VC/'+id,invDate:day(5),isGST:true,grandTotal:2100,custName:'Asha Rani',custState:'Punjab',custPin:'143001',custWhatsapp:'9876543210',dispatchMethod:'indiapost',dispatchDate:day(0),tracking:'EP11111'+String(1000+id)+'IN',invoiceStatus:'Active',itemsArr:[own],updatedAt:T0,invUpdatedAt:T0},x||{});
// a delivered India Post parcel that took n days
const got=(n,x)=>Object.assign({status:'Delivered',bookedAt:'Govt Printing Press SO',bookedOn:day(30),deliveredOn:day(30-n),lastEvent:'Delivered (Addressee)',lastEventTime:day(30-n)+'T08:00:00.000Z',updatedAt:T0},x||{});
const past=(days,ix,tx)=>{const I=[],D={};days.forEach((n,i)=>{const v=inv(100+i,Object.assign({dispatchDate:day(30)},ix));I.push(v);D[v.tracking]=got(n,tx)});return[I,D]};
const SUP=[{id:'sup1',name:'Test Traders Bathinda',updatedAt:T0},{id:'sup2',name:'Other House',updatedAt:T0},{id:'sup3',name:'Third',fromCity:'Surat',updatedAt:T0}];
async function app(invs,trk,f,seed){
  const be=makeBackend(),g=be.handleGet;be.handleGet=u=>{const p=new URL(u).searchParams;return p.get('action')==='linkKey'?{status:200,body:p.get('callback')+'({"error":"x"})'}:g(u)};
  be.sheets.Invoices=invs.map(x=>({...x,itemsArr:JSON.stringify(x.itemsArr)}));be.sheets.Suppliers=SUP.map(x=>({...x}));be.sheets.Tracking=Object.entries(trk).map(([id,t])=>({id,...t}));
  const page=await openApp(be,Object.assign({vc_inv:invs,vc_link_key:KEY,vc_sup:SUP},seed||{}));
  try{await page.waitForTimeout(1200);await waitIdle(page,60000);await page.evaluate(()=>{window._o=[];window.open=u=>{window._o.push(u);return{}}});await f(page,be);assert.deepEqual(page.errors,[])}finally{await page.close2()}}
const plan=(p,id)=>p.evaluate(i=>{const v=invoices.find(x=>String(x.id)===i);return vcPlanParcels(v,v.tracking.split(',').map(t=>t.trim()))},String(id));
const REAL=[2,1,1,2,4,2,1,2,2,1,2,1,1,4,4];
const only=process.env.ONLY,A=(n,f)=>(!only||only==='app')?T('App: '+n,f):0;

const GSRC=fs.readFileSync(process.env.GS||path.join(ROOT,'apps-script','Code.gs'),'utf8');
function gs(invs,trk){
  const tab=rows=>{const h=[...new Set(rows.flatMap(r=>Object.keys(r)))];return[h,...rows.map(r=>h.map(k=>r[k]===undefined?'':r[k]))]};
  const sheets={Invoices:tab(invs),Tracking:tab(trk)},cache={};
  const c={console,Date,Utilities:{formatDate:d=>new Date(d.getTime()+330*6e4).toISOString().slice(0,10),DigestAlgorithm:{},Charset:{},computeDigest:(a,s)=>[...crypto.createHash('sha256').update(s,'utf8').digest()].map(b=>b>127?b-256:b)},Session:{getScriptTimeZone:()=>'Asia/Kolkata'},
    PropertiesService:{getScriptProperties:()=>({getProperty:k=>k==='LINK_SECRET'?KEY:null,setProperty(){}})},CacheService:{getScriptCache:()=>({get:k=>cache[k]||null,put(k,v){cache[k]=v}})},
    SpreadsheetApp:{openById:()=>({getSheetByName:n=>{const g=sheets[n];return g&&{getLastRow:()=>g.length,getLastColumn:()=>g[0].length,getRange:(r,k,nr=1,nc=1)=>({getValues:()=>g.slice(r-1,r-1+nr).map(x=>x.slice(k-1,k-1+nc))})}}})},
    ContentService:{MimeType:{},createTextOutput:t=>({text:t,setMimeType(){return this}})},Logger:{log(){}}};
  vm.createContext(c);vm.runInContext(GSRC,c);return k=>c.doGet({parameter:{action:'track',k}}).text}
const row=(id,n,x)=>Object.assign({id,custName:'Asha Rani',custPhone:'9876543210',custAddress:'12 Mall Road',custPin:143001,grandTotal:4321,tracking:'EP111111111IN',dispatchDate:day(1),dispatchMethod:'indiapost',invoiceStatus:'Active',trkName:'n-'+n},x||{});

async function appTests(){
await Promise.all([
A('15 true parcels of 1 to 4 days give 1 to 5; the message, the bill and the sheet agree',()=>{const[I,D]=past(REAL);return app([inv(1),...I],D,async(p,be)=>{
  await p.evaluate(()=>{openShareModal(invoices.find(i=>i.id==='1'));shareTrackingWhatsApp()});await p.waitForTimeout(1500);await waitIdle(p);
  const m=new URL(await p.evaluate(()=>_o[0])).searchParams.get('text'),dd=n=>day(-n).slice(8);assert.match(m,new RegExp('Expected delivery: '+dd(1)+'[^\\n]* to '+dd(5)+' '));
  const s=JSON.parse(be.sheets.Invoices.find(x=>x.id==='1').trkPlan);assert.deepEqual(s,{EP111111001IN:{s:'Patiala',d:[1,5]}})})}),
A('7 parcels are not enough, 8 are; another state, start or courier is not mixed in',async()=>{
  let[I,D]=past([2,2,2,2,2,2,2]);await app([inv(1),...I],D,async p=>assert.deepEqual(await plan(p,1),{EP111111001IN:{s:'Patiala'}}));
  [I,D]=past([2,2,2,2,2,2,2,3]);await app([inv(1),inv(2,{custState:'Delhi'}),inv(3,{itemsArr:[ds()]}),inv(4,{tracking:'7D132636790'}),...I],D,async p=>{
    assert.deepEqual((await plan(p,1)).EP111111001IN.d,[2,4]);assert.equal((await plan(p,2)).EP111111002IN.d,undefined);assert.deepEqual(await plan(p,3),{EP111111003IN:{s:'Bathinda'}});assert.equal((await plan(p,4))['7D132636790'].d,undefined)})}),
A('import dates, ghost years, returns, future and impossible times never count',async()=>{
  const bads=[{lastEventTime:''},{lastEventTime:day(20)+'T08:00:00Z'},{bookedOn:'2001-01-01'},{bookedOn:''},{lastEvent:'Delivered to Sender'},{lastEvent:'Item Returned'},{status:'In Transit'},{bookedOn:day(1)},{deliveredOn:'x'}];
  for(const x of bads){const[I,D]=past([2,2,2,2,2,2,2,2],{},x);await app([inv(1),...I],D,async p=>assert.equal((await plan(p,1)).EP111111001IN.d,undefined,JSON.stringify(x)))}}),
A('one very slow parcel does not stretch the dates; same-day delivery still says at least 1 day',()=>{const[I,D]=past([0,0,0,0,0,1,1,1,1,1,1,1,30]);return app([inv(1),...I],D,async p=>assert.deepEqual((await plan(p,1)).EP111111001IN.d,[1,2]))}),
A('start: own, dropship, both kinds, pending supplier, booking office wins',()=>app([inv(1),inv(2,{itemsArr:[ds()]}),inv(3,{itemsArr:[own,ds()]}),inv(4,{itemsArr:[ds('__pending__')]}),inv(5,{itemsArr:[own,ds()]}),inv(6,{itemsArr:[own]}),inv(7,{itemsArr:[ds('sup3')]}),inv(8,{itemsArr:[ds('sup1'),ds('sup3')]}),inv(9,{itemsArr:[ds()]})],
  {EP111111005IN:{status:'In Transit',bookedAt:'Bathinda City SO',updatedAt:T0},EP111111006IN:{status:'In Transit',bookedAt:'Bathinda City SO',updatedAt:T0},EP111111009IN:{status:'In Transit',bookedAt:'INDIA',updatedAt:T0}},async p=>{
  const w=[];for(let i=1;i<=9;i++)w.push(Object.values(await plan(p,i))[0].s||'');assert.deepEqual(w,['Patiala','Bathinda','','','Bathinda','Bathinda','Surat','','Bathinda'])})),
A('dates already told do not change when more parcels arrive; a changed number is dropped, a new one added',()=>{const[I,D]=past(REAL);return app([inv(1,{trkPlan:'{"EP111111001IN":{"s":"Patiala","d":[3,6]},"EP999999999IN":{"s":"Patiala"}}',tracking:'EP111111001IN, EP222222222IN'}),...I],D,async p=>assert.deepEqual(await plan(p,1),{EP111111001IN:{s:'Patiala',d:[3,6]},EP222222222IN:{s:'Patiala',d:[1,5]}}))}),
A('two parcels: the message takes the widest dates',()=>{const[I,D]=past(REAL);return app([inv(1,{dispatchDate:'2026-12-10',tracking:'EP111111001IN, 7D132636790',trkPlan:'{"EP111111001IN":{"d":[1,3]},"7D132636790":{}}'}),...I],D,async p=>{
  const m=await p.evaluate(()=>{const v=invoices.find(i=>i.id==='1');return buildTrackingMessage(['EP111111001IN','7D132636790'],'A','2026-12-10','indiapost',null,'x',_vcPlan(v))});assert.match(m,/Expected delivery: 11 to 15 Dec 2026/)})}),
A('days ahead of schedule counts from the dates we told',()=>app([inv(1)],{},async p=>{const f=pl=>p.evaluate(x=>deliveryAheadDays('2026-12-10','2026-12-13',groupTrackingByCourier(['EP111111001IN'],'indiapost'),x),pl);assert.equal(await f({EP111111001IN:{d:[1,5]}}),2);assert.equal(await f(undefined),6);assert.equal(await f({EP111111001IN:{d:[1,2]}}),0)})),
A('damaged plans are ignored',()=>app([inv(1)],{},async p=>{for(const x of['[1]','null','{bad','7','{"EP111111001IN":{"d":["1",5]}}','{"EP111111001IN":{"d":[9,2]}}','{"EP111111001IN":{"d":[1,999]}}','{"EP111111001IN":7}','{"__proto__":{"d":[1,2]}}'])
  assert.deepEqual(await p.evaluate(s=>{const v={tracking:'EP111111001IN',trkPlan:s};return deliveryWindowRange(groupTrackingByCourier(['EP111111001IN'],'indiapost'),_vcPlan(v))},x),[4,9],x)})),
A('a newer bill from a device without the dates does not wipe them',()=>app([inv(1,{trkPlan:'{"A":{}}'})],{},async p=>assert.equal(await p.evaluate(()=>{const l={...invoices[0]};_mergeNewerInvoice(l,{id:'1',custName:'Asha',trkPlan:'',invUpdatedAt:new Date().toISOString()});return l.trkPlan}),'{"A":{}}'))),
A('supplier: "Parcels leave from" is filled from the name, saved to the sheet, cleaned, and fits a phone',()=>app([],{},async(p,be)=>{
  await p.evaluate(()=>openEditSupplier('sup1'));assert.equal(await p.inputValue('#sup-from'),'Bathinda');assert.equal(await p.evaluate(()=>document.documentElement.scrollWidth<=innerWidth),true);
  if(process.env.SHOT)await p.screenshot({path:process.env.SHOT+'/supplier.png'});
  await p.fill('#sup-from',' <b>Lud</b>hiana 1 ');await p.evaluate(()=>saveSupplier());await p.waitForTimeout(1200);const s=be.sheets.Suppliers.find(x=>x.id==='sup1');assert.doesNotMatch(s.fromCity,/[<>\d]/);
  await p.evaluate(()=>openEditSupplier('sup2'));assert.equal(await p.inputValue('#sup-from'),'');await p.evaluate(()=>{closeSupModal();openAddSupplier()});assert.equal(await p.inputValue('#sup-from'),'')})),
])}

function sheetTests(){return (async()=>{
const TR=(id,x)=>Object.assign({id,status:'In Transit',bookedAt:'Bathinda City SO',bookedOn:day(1),destination:'Amritsar Kty SO',scans:'[]'},x||{});
await T('Sheet: start, days and the first four PIN digits only; never the whole PIN, phone or address',()=>{const t=gs([row('1','asha',{trkPlan:'{"EP111111111IN":{"s":"Patiala","d":[1,5]}}'})],[TR('EP111111111IN')])('asha'),p=JSON.parse(t).parcels[0];
  assert.equal(p.start,'Patiala');assert.deepEqual(p.days,[1,5]);assert.equal(p.pin,'1430');assert.equal(p.from,'Bathinda City SO');for(const x of['143001','98765','Mall','4321','Rani'])assert(!t.includes(x),x)});
await T('Sheet: old bills, damaged plans and odd PINs still answer',()=>{for(const x of[{},{trkPlan:''},{trkPlan:'{bad'},{trkPlan:'[]'},{trkPlan:'null'},{trkPlan:'{"EP111111111IN":{"d":[5,1],"s":{"a":1}}}'},{trkPlan:'{"EP111111111IN":{"d":["=1",2]}}'}]){const p=JSON.parse(gs([row('1','asha',x)],[TR('EP111111111IN')])('asha')).parcels[0];assert.equal(p.start,'');assert.equal(p.days,null)}
  for(const[v,w]of[['',''],['14300',''],['143 001','1430'],['abc',''],['0123456',''],['143001 Punjab','']])assert.equal(JSON.parse(gs([row('1','asha',{custPin:v})],[TR('EP111111111IN')])('asha')).parcels[0].pin,w,v)});
await T('Sheet: a parcel India Post has not scanned yet (booked 2001, office INDIA) has no booking date or office',()=>{for(const x of[{bookedOn:'2001-01-01',bookedAt:'INDIA'},{bookedOn:'Mon Jan 01 2001 00:00:00 GMT+0530',bookedAt:'N/A'},{bookedOn:'',bookedAt:'—'}]){const p=JSON.parse(gs([row('1','asha')],[TR('EP111111111IN',x)])('asha')).parcels[0];assert.equal(p.booked,'');assert.equal(p.from,'')}});
await T('Sheet: a bill sent before the app kept a start: own stock is Patiala; dropship, both kinds and damaged suits are not guessed',()=>{for(const[i,w]of[[[own],'Patiala'],[[ds()],''],[[own,ds()],''],[[],''],['{bad',''],[[null],''],['7','']])assert.equal(JSON.parse(gs([row('1','asha',{itemsArr:typeof i==='string'?i:JSON.stringify(i)})],[TR('EP111111111IN')])('asha')).parcels[0].start,w,JSON.stringify(i));
  assert.equal(JSON.parse(gs([row('1','asha',{itemsArr:JSON.stringify([own]),trkPlan:'{"EP111111111IN":{}}'})],[TR('EP111111111IN')])('asha')).parcels[0].start,'')});
})()}

async function pageTests(){
const HOME=process.env.HOME_PAGE||path.join(ROOT,'..','vismaadcreations.github.io','index.html'),MT={html:'text/html',js:'application/javascript',jpg:'image/jpeg',png:'image/png'};
const srv=http.createServer((r,a)=>{const u=decodeURIComponent(r.url.split('?')[0]);const f=u==='/'?HOME:u.startsWith('/vismaad/')?path.join(ROOT,u.slice(9)):'';fs.readFile(f+(f.endsWith('/')?'index.html':''),(e,d)=>{a.writeHead(e?404:200,{'Content-Type':MT[f.split('.').pop()]||'text/html'});a.end(d)})});
await new Promise(r=>srv.listen(0,r));const base='http://127.0.0.1:'+srv.address().port,br=await chromium.launch({args:['--use-gl=swiftshader','--enable-webgl','--ignore-gpu-blocklist']});
const P=x=>Object.assign({no:'EP111111111IN',via:'',status:'In Transit',booked:day(2),from:'Govt Printing Press SO',to:'Amritsar Kty SO',delivered:'',updated:day(0)+'T05:30:00.000Z',start:'Patiala',pin:'1430',days:[1,5],scans:[[day(2)+'T09:00:00Z','Item Booked','Govt Printing Press SO'],[day(1)+'T11:00:00Z','Received','Ludhiana PH']]},x||{});
const page=async(ps,f,o={})=>{const c=await br.newContext({viewport:{width:o.w||390,height:844},deviceScaleFactor:process.env.SHOT?2:1,reducedMotion:'reduce'});const p=await c.newPage(),errs=[],asks=[];
  p.on('pageerror',e=>errs.push(e.message));p.on('console',m=>{if(/Content Security|Uncaught/.test(m.text()))errs.push(m.text())});p.on('request',r=>{if(!r.url().startsWith(base)&&!/^(data|blob)/.test(r.url()))asks.push(r.url())});
  if(!process.env.SHOT)await p.route(/fonts\.g/,r=>r.abort());if(o.block)await p.route(o.block,r=>r.abort());await p.route(/three|parcel3d/,r=>r.abort());
  await p.route(/script\.google\.com/,r=>{const s=new URL(r.request().url()).searchParams;r.fulfill({contentType:'application/javascript',body:s.get('callback')+'('+JSON.stringify({ok:true,name:'Asha',sent:day(2),via:'indiapost',manual:!!o.manual,manualOn:'',parcels:ps})+')'})});
  try{await p.goto(base+(o.url||'/vismaad/t/?asha'));await p.waitForSelector('.steps');await p.waitForTimeout(o.wait||700);await f(p,()=>p.evaluate(()=>[...document.querySelectorAll('.jmap .lb text')].map(x=>x.textContent)),asks);assert.deepEqual(errs,[]);assert(await p.evaluate(()=>document.documentElement.scrollWidth<=innerWidth),'sideways');
    // no label leaves the map or lies on another
    assert.deepEqual(await p.evaluate(()=>[...document.querySelectorAll('.jmap')].flatMap(m=>{const b=m.getBoundingClientRect(),r=[...m.querySelectorAll('.lb rect')].map(x=>x.getBoundingClientRect()),o=[];r.forEach((x,i)=>{if(x.left<b.left-1||x.right>b.right+1||x.top<b.top-1||x.bottom>b.bottom+1)o.push('out');r.slice(i+1).forEach(y=>{if(x.left<y.right-2&&y.left<x.right-2&&x.top<y.bottom-2&&y.top<x.bottom-2)o.push('over')})});return o})),[]);
    if(process.env.SHOT&&o.shot)await p.screenshot({path:process.env.SHOT+'/'+o.shot+'.png',fullPage:true})}finally{await c.close()}};
const S=(e,pl,n=1)=>[day(n)+'T11:00:00Z',e,pl];const C=(n,ps,o,f)=>T('Page: '+n,()=>page(ps,f,o));
await Promise.all([
...[360,390,820,1366].map(w=>C('map at '+w+' px, nothing asked of any outside map service',[P()],{w,shot:'page-'+w},async(p,l,asks)=>{assert.deepEqual((await l()).sort(),['Amritsar','Ludhiana','Patiala']);assert(asks.every(u=>/script\.google\.com|fonts\.g/.test(u)),asks.join());assert.match(await p.innerText('.eta'),/^Expected by \d+ \w+ 20\d\d$/)})),
C('the short address shows the same map',[P()],{url:'/?asha'},async(p,l)=>assert.equal((await l()).length,3)),
C('dates: both ends ahead, standard when none, past dates hidden',[P({booked:day(0),days:[2,5]}),P({no:'EP111111112IN',booked:day(0),days:null}),P({no:'EP111111113IN',booked:day(9)}),P({no:'EP111111114IN',booked:day(0),days:[5,'9']})],{},async p=>{const e=await p.locator('.eta').allInnerTexts();assert.equal(e.length,3);const d=n=>String(+day(-n).slice(8));assert.match(e[0],new RegExp('between '+d(2)+'\\b.* and '+d(5)+' '));for(const i of[1,2])assert.match(e[i],new RegExp('between '+d(4)+'\\b.* and '+d(9)+' '))})]);
await Promise.all([
C('dropship: Bathinda before any scan; the booking office wins later',[P({from:'',start:'Bathinda',pin:'1800',to:'',scans:[]}),P({no:'EP111111112IN',from:'Bathinda City SO',scans:[]})],{shot:'dropship'},async(p,l)=>assert.deepEqual((await l()).sort(),['Amritsar','Bathinda','Bathinda','Jammu'])),
C('far away with two scans; close to the end',[P({pin:'6000',to:'Anna Road H.O',scans:[S('Dispatched','New Delhi RS TMO',2),S('Dispatched','Bengaluru Transshipment Centre')]})],{shot:'far'},async(p,l)=>{assert.deepEqual((await l()).sort(),['Bengaluru','Chennai','Patiala']);assert.equal(await p.locator('.jmap .stop').count(),1)}),
C('unknown and same-name places say On the way, never a wrong town',[P({pin:'3350',to:'Sriganganagar H.O',scans:[S('Received','Xyz Point')]}),P({no:'EP111111112IN',pin:'1800',to:'Jammu HO',scans:[S('Received','Ludhiana PH',2),S('Received','Udaipur HO')]}),P({no:'EP111111113IN',scans:[S('Received','Pali Pahari BO')]})],{},async(p,l)=>{const t=await l();assert.equal(t.filter(x=>x==='On the way').length,3,t.join());assert(!t.some(x=>/Udaipur|Pali/.test(x)))}),
C('delivered, same city, own city, next town',[P({status:'Delivered',delivered:day(0)}),P({no:'EP111111112IN',pin:'1470',to:'Patiala HO',status:'Delivered',delivered:day(0)}),P({no:'EP111111113IN',scans:[S('Received','Amritsar PH')]}),P({no:'EP111111114IN',pin:'1471',to:'Samana SO',scans:[]})],{shot:'done'},async(p,l)=>{const t=await l();assert(t.includes('Delivered in Patiala'));assert(t.includes('Your city'));assert.equal(await p.locator('.jmap .tick').count(),2);assert.equal(await p.locator('.jmap').count(),4)}),
C('no start (both kinds) or no place: no map, page as before',[P({from:'',start:'',scans:[]}),P({no:'EP111111112IN',pin:'',to:'Nowhere XY SO'}),P({no:'EP111111113IN',pin:'9999',to:'',scans:[]})],{},async p=>{assert.equal(await p.locator('.jmap').count(),0);assert.equal(await p.locator('.mapc:visible').count(),0);assert.equal(await p.locator('.steps').count(),3)}),
C('map files missing: page as before',[P()],{block:/journey\.js|\/map\.js/},async p=>{assert.equal(await p.locator('.jmap').count(),0);assert.equal(await p.locator('.copy').count(),1)}),
C('answers from the older sheet script still work',[(({start,pin,days,...r})=>r)(P())],{},async(p,l)=>assert.equal((await l()).length,3)),
C('markup and odd shapes are text or ignored',[P({start:'<img src=x onerror=window.pwn=1>',from:'__proto__',pin:'constructor',to:'<script>window.pwn=1</script>',days:{length:2},scans:[S('Received','<svg onload=window.pwn=1>'),S('Received','constructor'),S('x','A'.repeat(5e4))]}),P({no:'EP111111112IN',days:[1,1e9],pin:['1430'],start:7,scans:[S('Received','toString')]})],{},async p=>assert.equal(await p.evaluate(()=>window.pwn),undefined)),
]);
await T('Every four-digit PIN area draws a map that stays inside its box, fast',async()=>{const c=await br.newPage();await c.goto(base+'/vismaad/t/box.jpg');await c.addScriptTag({url:base+'/vismaad/t/map.js'});await c.addScriptTag({url:base+'/vismaad/t/journey.js'});
  const r=await c.evaluate(()=>{const out=[],t=performance.now();let n=0;for(const r of VMAP.pins.split('|')){const pin=r.split(',')[0];for(const start of['Patiala','Bathinda']){n++;const v=VJourney.draw({start,pin,stage:0,scans:[]});if(!v){out.push(pin+' none');continue}if(/NaN|undefined|Infinity/.test(v.outerHTML.slice(-3000)))out.push(pin+' NaN')}}return{out,n,ms:performance.now()-t}});assert.deepEqual(r.out,[]);assert(r.n>3000);assert(r.ms/r.n<60,'slow '+r.ms/r.n)});
await br.close();srv.close()}

(async()=>{if(!only||only==='app')await appTests();if(!only||only==='sheet')await sheetTests();if(!only||only==='page')await pageTests();
console.log(ok+' passed, '+bad+' failed');process.exit(bad?1:0)})().catch(e=>{console.log('FAIL',e);process.exit(1)});
