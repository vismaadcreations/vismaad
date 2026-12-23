// Code.gs v13: customer links (tracking page, scratch card). Runs the whole Code.gs with fake Google services.
const fs=require('fs'),vm=require('vm'),assert=require('assert'),crypto=require('crypto');
const src=fs.readFileSync(process.env.GS||require('path').join(__dirname,'..','apps-script','Code.gs'),'utf8');
const ID='1797140074492000531',SECRET='ab'.repeat(24);
const sha=s=>crypto.createHash('sha256').update(s,'utf8').digest('hex');
const sig=(kind,id,s=SECRET)=>id+'.'+sha('link:'+s+':'+kind+':'+id).slice(0,16);
const tab=rows=>{const h=[...new Set(rows.flatMap(r=>Object.keys(r)))];return[h,...rows.map(r=>h.map(k=>r[k]===undefined?'':r[k]))]};
const SC=JSON.stringify([['2026-12-22T11:00:00.000Z','Item Booked','Jalandhar HO'],['2026-12-23T20:35:00.000Z','Dispatched','Delhi NSH']]);
const base=()=>({
  Invoices:tab([{id:ID,invNo:'VC/9',custName:'Mrs. Harpreet Kaur',custPhone:'9876543210',custWhatsapp:'9876543211',custAddress:'12 Mall Road Ludhiana',custPin:'141001',grandTotal:4321.5,shippingCost:105.25,
    tracking:'cp111111111in, 7D132636790',dispatchDate:new Date('2026-12-21T18:30:00Z'),dispatchMethod:'indiapost',invoiceStatus:'Active',courierOverride:''},
   {id:'1797140074492000999',custName:'Other Person',tracking:'CP999999999IN',invoiceStatus:'Active'},{id:'77',custName:'Gone',tracking:'CP1',invoiceStatus:'Cancelled'},{id:'78',custName:'New',tracking:'',invoiceStatus:'Active'}]),
  Tracking:tab([{id:'CP111111111IN',status:'In Transit',bookedOn:'2026-12-22',bookedAt:'Jalandhar HO',destination:'Ludhiana HO',scans:SC,tariff:105.25,bookingRef:'Ref 1600',updatedAt:'2026-12-24T05:30:00.000Z'},
    {id:'7D132636790',status:'In Transit',lastEventDetail:'Arrived',lastEventTime:new Date('2026-12-23T04:00:00Z'),lastEventLocation:'Ambala'}]),
  Coupons:tab([{id:'C'+ID,invId:ID,name:'Harpreet Kaur',phones:'9876543210',code:'VC-75-ABCD',amount:75,status:'active',sentAt:'2026-12-26T00:00:00Z',expDate:new Date('2027-01-24T18:30:00Z'),profit:900},
    {id:'Cnew',name:'A',code:'VC-50-ABCD',amount:50,status:'active',sentAt:'',expDate:''},{id:'Csp',name:'A',code:'VC-S150-ABCD',amount:150,status:'active',sentAt:'',special:'TRUE',days:'60'},{id:'Cx',name:'A',code:'VC-50-ABCD',amount:50,status:'active',days:'90'},{id:'Cused',code:'VC-50-ABCE',amount:50,status:'used'},{id:'Cold',code:'VC-50-ABCF',amount:50,status:'active',sentAt:'x',expDate:'2026-12-01'},
    {id:'Coff',amount:50,status:'offered'},{id:'Cbad',code:'<b>x</b>',amount:50,status:'active'}])});
function ctx(sheets=base(),o={}){const props=o.nosecret?{}:{LINK_SECRET:SECRET},log=[],cache={};
  const fmt=(d,tz,f)=>new Date(d.getTime()+330*6e4).toISOString().slice(0,10);
  const mk=n=>{const g=sheets[n];return g&&{getLastRow:()=>g.length,getLastColumn:()=>g[0].length,getRange:(r,c,nr=1,nc=1)=>({getValues:()=>g.slice(r-1,r-1+nr).map(x=>x.slice(c-1,c-1+nc))})}};
  const c={console,_log:log,_props:props,_cache:cache,Date:class extends Date{constructor(...a){a.length?super(...a):super('2026-12-24T06:00:00Z')}static now(){return Date.parse('2026-12-24T06:00:00Z')}},
  Utilities:{formatDate:fmt,getUuid:()=>crypto.randomUUID(),DigestAlgorithm:{SHA_256:1},Charset:{UTF_8:1},computeDigest:(a,s)=>[...crypto.createHash('sha256').update(s,'utf8').digest()].map(b=>b>127?b-256:b)},
  Session:{getScriptTimeZone:()=>'Asia/Kolkata'},PropertiesService:{getScriptProperties:()=>({getProperty:k=>props[k]===undefined?null:props[k],setProperty:(k,v)=>{props[k]=String(v)},deleteProperty:k=>{delete props[k]}})},
  SpreadsheetApp:{openById:()=>{log.push('sheet');return{getSheetByName:mk}},flush(){}},LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}}),getUserLock:()=>({tryLock:()=>true,releaseLock(){}})},
  CacheService:{getScriptCache:()=>({get:k=>cache[k]||null,put(k,v,s){cache[k]=v;cache._s=s}})},ContentService:{MimeType:{},createTextOutput:t=>({text:t,setMimeType(){return this}})},Logger:{log(){}},MailApp:{}};
  vm.createContext(c);vm.runInContext(src,c);c.deviceAllowed=t=>t==='good';return c}
const raw=(c,p)=>c.doGet({parameter:p}).text,get=(c,p)=>JSON.parse(raw(c,p));
let n=0;const T=(name,f)=>{f();n++;console.log('PASS',name)};
T('tracking link: first name, parcels, scans, dates in Indian time',()=>{const r=get(ctx(),{action:'track',k:sig('t',ID)});assert.equal(r.ok,true);assert.equal(r.name,'Harpreet');assert.equal(r.sent,'2026-12-22');
  assert.deepEqual(r.parcels.map(p=>p.no),['CP111111111IN','7D132636790']);assert.equal(r.parcels[0].scans.length,2);assert.equal(r.parcels[0].to,'Ludhiana HO');assert.deepEqual(r.parcels[1].scans,[['2026-12-23T04:00:00.000Z','Arrived','Ambala']])});
T('never sends phone, address, PIN, bill number, price, postage or surname',()=>{const c=ctx(),t=raw(c,{action:'track',k:sig('t',ID)})+raw(c,{action:'gift',k:sig('g','C'+ID)});for(const x of['98765','Mall Road','141001','VC/9','4321','105.25','1600','Kaur','900','profit','phones'])assert(!t.includes(x),x)});
T('wrong, missing or swapped signatures are refused before any sheet is opened',()=>{const c=ctx();for(const k of[undefined,'',ID,ID+'.',ID+'.'+'0'.repeat(16),sig('g',ID),sig('t',ID).toUpperCase(),sig('t',ID)+'0',sig('t','77').replace('77','78'),sig('t',ID,'cd'.repeat(24)),"' OR 1=1",'__proto__.'+'a'.repeat(16),{}])assert.equal(get(c,{action:'track',k}).state,'notfound');
  assert.equal(get(c,{action:'gift',k:sig('t','C'+ID)}).state,'notfound');assert(!c._log.includes('sheet'))});
T('no secret yet: every link is refused',()=>{const c=ctx(base(),{nosecret:1});assert.equal(get(c,{action:'track',k:sig('t',ID,'')}).ok,false);assert.equal(get(c,{action:'track',k:sig('t',ID,'null')}).ok,false)});
T('secret only for signed-in devices, made once',()=>{const c=ctx(base(),{nosecret:1});assert(get(c,{action:'linkKey',t:'bad'}).authRequired);assert(!/[a-f0-9]{48}/.test(raw(c,{action:'linkKey'})));const a=get(c,{action:'linkKey',t:'good'}).key,b=get(c,{action:'linkKey',t:'good'}).key;assert.match(a,/^[a-f0-9]{48}$/);assert.equal(a,b);assert.equal(get(c,{action:'track',k:sig('t',ID,a)}).ok,true)});
T('cancelled bill is closed; bill with no number yet answers with no parcels; unknown bill not found',()=>{const c=ctx();assert.equal(get(c,{action:'track',k:sig('t','77')}).state,'closed');assert.deepEqual(get(c,{action:'track',k:sig('t','78')}).parcels,[]);assert.equal(get(c,{action:'track',k:sig('t','404')}).state,'notfound')});
T('an id Google rounded to 15 digits is still found, but never when two bills fit',()=>{const s=base();s.Invoices[1][0]=1797140074490000000;s.Invoices[2][0]=1797140999990000000;assert.equal(get(ctx(s),{action:'track',k:sig('t',ID)}).ok,false);
  s.Invoices[1][0]=1797140074492000000;assert.equal(get(ctx(s),{action:'track',k:sig('t',ID)}).name,'Harpreet');s.Invoices[2][0]=1797140074492001000;assert.equal(get(ctx(s),{action:'track',k:sig('t',ID)}).state,'notfound')});
T('answers are kept 60 seconds, so a busy link does not read the sheet each time',()=>{const c=ctx();for(let i=0;i<5;i++)get(c,{action:'track',k:sig('t',ID)});assert.equal(c._log.length,1);assert.equal(c._cache._s,60)});
T('scratch card: ready, not yet dated, used, expired, not created, odd code',()=>{const c=ctx(),g=id=>get(c,{action:'gift',k:sig('g',id)});assert.deepEqual(g('C'+ID),{ok:true,name:'Harpreet',code:'VC-75-ABCD',amount:75,min:1500,exp:'2027-01-25',days:30});assert.equal(g('Cnew').exp,'');assert.equal(g('Csp').days,60);assert.equal(g('Cx').days,30);assert.equal(g('Cused').state,'used');assert.equal(g('Cold').state,'expired');assert.equal(g('Coff').state,'closed');assert.equal(g('Cbad').state,'closed');assert(!raw(c,{action:'gift',k:sig('g','Coff')}).includes('50'))});
T('damaged scans or courier notes do not break the page',()=>{for(const bad of['{oops','null','[1,2]','[["x","y"]]','{"a":1}']){const s=base();s.Tracking[1][s.Tracking[0].indexOf('scans')]=bad;s.Invoices[1][s.Invoices[0].indexOf('courierOverride')]=bad;const r=get(ctx(s),{action:'track',k:sig('t',ID)});assert.equal(r.ok,true);assert.deepEqual(r.parcels[0].scans,[])}});
T('first names: titles dropped, markup dropped, Punjabi and Hindi kept',()=>{const f=ctx().linkFirstName;assert.equal(f('Dr. Simran Bedi'),'Simran');assert.equal(f('<img src=x>'),'img');assert.equal(f('ਹਰਪ੍ਰੀਤ ਕੌਰ'),'ਹਰਪ੍ਰੀਤ');assert.equal(f('प्रिया शर्मा'),'प्रिया');assert.equal(f(''),'');assert.equal(f('Mrs'),'')});
T('older public answers still work',()=>{const c=ctx();assert.equal(get(c,{action:'ping'}).ok,true);assert(get(c,{action:'readAll',t:'bad'}).authRequired)});
console.log(n+' passed');
