// Code.gs v10/v11 (with app v14.94.0/v14.95.0): read-only iPhone widget link. Runs the whole Code.gs with fake Google services.
const fs=require('fs'),vm=require('vm'),assert=require('assert'),crypto=require('crypto');
const FILE=process.env.GS||require('path').join(__dirname,'..','apps-script','Code.gs');
const src=fs.readFileSync(FILE,'utf8');

// ── fake Google services ──
function fakeSheet(rows){ // rows: array of arrays, first = headers
  const sh={rows,getLastRow:()=>sh.rows.length,getLastColumn:()=>sh.rows[0]?sh.rows[0].length:0,
    getDataRange:()=>({getValues:()=>sh.rows.map(r=>r.slice())}),
    getRange:(r,c,nr,nc)=>({getValues:()=>sh.rows.slice(r-1,r-1+nr).map(x=>x.slice(c-1,c-1+nc)),setValues:v=>{v.forEach((row,i)=>{sh.rows[r-1+i]=sh.rows[r-1+i]||[];row.forEach((x,j)=>sh.rows[r-1+i][c-1+j]=x);});}}),
    appendRow:r=>sh.rows.push(r),deleteRows:()=>{}};
  return sh;
}
function toRows(objs){if(!objs.length)return[];const h=[...new Set(objs.flatMap(o=>Object.keys(o)))];return[h].concat(objs.map(o=>h.map(k=>o[k]===undefined?'':o[k])));}
function makeCtx(data,opts={}){
  const props={},sheets={};
  Object.entries(data).forEach(([k,v])=>sheets[k]=fakeSheet(toRows(v)));
  const ss={getSheetByName:n=>sheets[n]||null,insertSheet:n=>(sheets[n]=fakeSheet([]))};
  const ctx={
    console,
    Utilities:{DigestAlgorithm:{SHA_256:'sha256'},Charset:{UTF_8:'utf8'},
      computeDigest:(a,s)=>[...crypto.createHash('sha256').update(String(s),'utf8').digest()].map(b=>b>127?b-256:b),
      getUuid:()=>crypto.randomUUID(),
      formatDate:(d,tz,f)=>{const x=new Date(d.getTime()+(tz==='Asia/Kolkata'?330*60000:0));return x.toISOString().slice(0,10);}},
    Session:{getScriptTimeZone:()=>'Asia/Kolkata'},
    PropertiesService:{getScriptProperties:()=>({getProperty:k=>props[k]===undefined?null:props[k],setProperty:(k,v)=>{props[k]=String(v);},deleteProperty:k=>{delete props[k];}})},
    SpreadsheetApp:{openById:()=>ss,flush:()=>{}},
    LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock:()=>{}})},
    CacheService:{getScriptCache:()=>({get:()=>null,put:()=>{}})},
    ContentService:{MimeType:{JSON:'json',JAVASCRIPT:'js'},createTextOutput:t=>({text:t,setMimeType(m){this.mime=m;return this;}})},
    Logger:{log:()=>{}},MailApp:{getRemainingDailyQuota:()=>100,sendEmail:()=>{}},
  };
  vm.createContext(ctx);vm.runInContext(src,ctx);
  ctx.deviceAllowed=t=>t==='good-token'; // signed-in device check is tested elsewhere
  ctx._props=props;ctx._sheets=sheets;
  return ctx;
}
const get=(ctx,p)=>{const out=ctx.doGet({parameter:p});const t=out.text;const m=/^[\w$.]+\((.*)\)$/s.exec(t);return JSON.parse(m?m[1]:t);};

const NOW=new Date('2026-12-16T08:30:00Z'); // 2:00 pm in India
const TODAY='2026-12-16';
const inv=(id,date,extra)=>Object.assign({id,invNo:'INV-'+id,invDate:date,grandTotal:'1000',invoiceStatus:'Active',dispatchMethod:'indiapost',tracking:'',custName:'Secret Name '+id,phone:'98765'+id,address:'House '+id},extra||{});
const DATA=()=>({
  Invoices:[
    inv('1',TODAY,{grandTotal:'1250.50',tracking:'EA100000001IN'}),
    inv('2',TODAY,{grandTotal:'2000',dispatchMethod:'walkin'}),
    inv('3',TODAY,{grandTotal:'999',invoiceStatus:'Cancelled'}),        // cancelled: not a sale, not to send
    inv('4','2026-12-15',{grandTotal:'500'}),                            // yesterday, no tracking: to send
    inv('5','2026-12-10',{tracking:'EA500000005IN'}),                   // India Post, delivered
    inv('6','2026-12-11',{tracking:'EA600000006IN, EA600000007IN'}),    // two parcels, one not delivered
    inv('7','2026-12-12',{tracking:'EA600000006IN'}),                   // same number again: counted once
    inv('8','2026-12-12',{isShipped:'true'}),                           // shipped by hand: not to send
    inv('9','2026-12-12',{deliveredManual:'true',tracking:'EA900000009IN'}), // marked delivered: neither
    inv('10','2026-05-01'),                                             // before the pending cut-off
    inv('11','2026-12-13',{dispatchMethod:'hand'}),                     // hand delivery: never to send
    inv('12','2026-12-13',{tracking:'D1234567890'}),                    // DTDC number: not India Post
    inv('13','2026-12-13',{invoiceStatus:'Returned',tracking:'EA130000013IN'}),
    inv('14',TODAY,{grandTotal:'700'}),                                 // deleted below
    inv('15',new Date('2026-12-15T18:30:00Z'),{grandTotal:'300',tracking:'EA150000015IN'}), // a date cell = 16 Dec in India
    inv('16','2026-12-10'),                                             // 6 days ago, no tracking: to send (v10.1: last 7 days)
    inv('17','2026-12-09'),                                             // 7 days ago: too old to count as to send
    inv('18','2026-12-01',{dispatchMethod:''}),                         // old, dispatch not specified: not to send
    inv('19','2026-11-16',{grandTotal:'4000'}),                         // last month, same day number: counts for last month
    inv('20','2026-11-17',{grandTotal:'9999'}),                         // last month after today's day number: left out
  ],
  DeletedIds:[{id:'14',deletedAt:'2026-12-16T05:00:00Z'}],
  Tracking:[{id:'EA500000005IN',status:'Delivered',updatedAt:'2026-12-13T10:00:00Z'},{id:'EA600000006IN',status:'In Transit',updatedAt:'2026-12-14T09:00:00Z'},{id:'EA600000007IN',status:' delivered '},{id:'EA100000001IN',status:'Booked',source:'track123',updatedAt:'2026-12-16T07:00:00Z'},{id:'D1234567890',status:'In Transit',updatedAt:'2026-12-16T08:00:00Z'}],
  PayClaims:[
    {id:'C1',price:'1500',amount:'1499.97',createdAt:'2026-12-16T04:00:00Z',status:'open'},          // paid by SMS, not billed
    {id:'C2',price:'800',amount:'799.98',createdAt:'2026-12-16T04:00:00Z',status:'open',invId:'1'},  // paid and billed
    {id:'C3',price:'3000',amount:'2999.95',createdAt:'2026-12-16T04:00:00Z',status:'open',parts:'1700|1300'}, // half paid
    {id:'C4',price:'600',amount:'599.99',createdAt:'2026-12-16T04:00:00Z',status:'open',paidMark:'you'}, // marked paid by hand
    {id:'C5',price:'444',amount:'443.99',createdAt:'2026-12-16T04:00:00Z',status:'open'},             // nothing paid yet
    {id:'C6',price:'778',amount:'777.77',createdAt:'2026-12-13T05:00:00Z',status:'open'},             // waiting 3 days
    {id:'C7',price:'900',amount:'899.99',createdAt:'2026-12-01T05:00:00Z',status:'cancelled'},        // cancelled: not waiting
  ],
  PayRecs:[
    {id:'R2',utr:'222222222222',claimId:'C2',updatedAt:'x'},
    {id:'R3',utr:'333333333333',claimId:'C3',updatedAt:'x'},
    {id:'R9',utr:'999999999999',notSale:'true',updatedAt:'x'},
    {id:'RM',utr:'M1765862400000123',amount:'250',mode:'cash',at:'2026-12-16T05:00:00Z',updatedAt:'x'},          // cash added by hand, no bill
    {id:'RB',utr:'M1765862400000456',amount:'400',mode:'cash',invId:'2',at:'2026-12-16T05:00:00Z',updatedAt:'x'}, // cash on a bill
  ],
  BankAlerts:[
    {id:'U111111111111',utr:'111111111111',amount:'1499.97',txnAt:'2026-12-16T10:00:00+05:30'}, // matches C1 by amount
    {id:'U222222222222',utr:'222222222222',amount:'799.98',txnAt:'2026-12-16T10:00:00+05:30'},
    {id:'U333333333333',utr:'333333333333',amount:'1700',txnAt:'2026-12-16T10:00:00+05:30'},
    {id:'U999999999999',utr:'999999999999',amount:'5000',txnAt:'2026-12-16T10:00:00+05:30'},   // not a sale
    {id:'U012345678901',utr:'12345678901',amount:'120',txnAt:'2026-12-16T11:00:00+05:30'},     // unknown money, lost its 0
  ],
});
const tests=[];const T=(n,f)=>tests.push({n,f});

// ── unit: the numbers ──
T('Unit: widgetNumbers counts today\'s sales, money to bill, parcels to send and India Post parcels',()=>{
  const c=makeCtx(DATA());
  const n=JSON.parse(JSON.stringify(c.widgetNumbers(c.widgetData(),TODAY)));
  assert.deepEqual(n.sales,{n:3,amt:3550.5},'bills 1, 2 and 15 (cancelled 3 and deleted 14 left out)');
  // to bill: C1 (1499.97 by SMS), C4 (599.99 marked paid), cash 250 by hand, unknown 120
  assert.deepEqual(n.toBill,{n:4,amt:2469.96});
  assert.equal(n.toSend,2,'bills 4 and 16 (no tracking, not walk-in/hand, not shipped, dated in the last 7 days)');
  assert.equal(n.ipPending,3,'EA1.. booked, EA6..06 in transit, EA15.. no record yet; delivered, manual and returned left out');
});
T('Unit (v11): 7 days of sales, yesterday, month so far vs same days last month',()=>{
  const c=makeCtx(DATA());
  const n=JSON.parse(JSON.stringify(c.widgetNumbers(c.widgetData(),TODAY)));
  assert.deepEqual(n.days,[{d:'2026-12-10',amt:2000},{d:'2026-12-11',amt:1000},{d:'2026-12-12',amt:3000},{d:'2026-12-13',amt:2000},{d:'2026-12-14',amt:0},{d:'2026-12-15',amt:500},{d:'2026-12-16',amt:3550.5}]);
  assert.deepEqual(n.yday,{n:1,amt:500});
  assert.deepEqual(n.month,{n:14,amt:14050.5});
  assert.deepEqual(n.prevMonth,{n:1,amt:4000});
});
T('Unit (v11): waiting for bank = sales with a QR and no money yet (or not all parts), with the oldest age in days',()=>{
  const c=makeCtx(DATA());
  const n=c.widgetNumbers(c.widgetData(),TODAY);
  assert.deepEqual(JSON.parse(JSON.stringify(n.waiting)),{n:3,oldestDays:3},'C3 half paid, C5, C6 (3 days); C7 cancelled and paid ones left out');
  const c2=makeCtx({PayClaims:[{id:'P1',price:'2000',amount:'2000',createdAt:'2026-12-15T04:00:00Z',status:'open'},{id:'P2',price:'300',amount:'300',createdAt:'2026-12-15T04:00:00Z',status:'open'}],
    PayRecs:[{id:'a',utr:'444444444444',claimId:'P1'},{id:'b',utr:'555555555555',claimId:'P2'}],BankAlerts:[{id:'U444444444444',utr:'444444444444',amount:'500',txnAt:'2026-12-16T10:00:00+05:30'},{id:'U555555555555',utr:'555555555555',amount:'295',txnAt:'2026-12-16T10:00:00+05:30'}]});
  const n2=c2.widgetNumbers(c2.widgetData(),TODAY);
  assert.deepEqual(JSON.parse(JSON.stringify(n2.waiting)),{n:1,oldestDays:1},'P1 got 500 of 2000: still waiting; P2 got 295 of 300 (within Rs 10): received');
  assert.equal(n2.toBill.n,1,'P2 is to bill');
});
T('Unit (v11, v14): India Post last update = the day of the newest India Post record (not Track123, not other couriers)',()=>{
  const d=DATA();d.Invoices=d.Invoices.filter(i=>!/EA/.test(i.tracking)); // nothing undelivered
  const c=makeCtx(d);
  assert.equal(c.widgetNumbers(c.widgetData(),TODAY).ipUpdated,'2026-12-13T18:30:00.000Z','start of 14 Dec in India');
  const e=makeCtx({});assert.equal(e.widgetNumbers(e.widgetData(),TODAY).ipUpdated,'');
});
T('Unit (v14): while an undelivered parcel is behind, the widget gets the oldest day, never "today"',()=>{
  const day=x=>Math.floor((NOW-Date.parse(x))/864e5);
  const run=(invs,trk)=>{const c=makeCtx({Invoices:invs,Tracking:trk});return c.widgetNumbers(c.widgetData(),TODAY).ipUpdated;};
  const two=[inv('a','2026-12-08',{tracking:'EA100000001IN'}),inv('b','2026-12-09',{tracking:'EA200000002IN'})];
  const tr=(id,u,s)=>({id:id,status:s||'In Transit',updatedAt:u});
  const fresh=tr('EA100000001IN','2026-12-16T08:00:00Z');
  assert.equal(day(run(two,[fresh,tr('EA200000002IN','2026-12-16T07:00:00Z')])),0,'both today');
  assert.equal(day(run(two,[fresh,tr('EA200000002IN','2026-12-15T13:53:00Z')])),1,'yesterday evening is 1 day, though under 24 hours');
  assert.equal(day(run(two,[fresh,tr('EA200000002IN','2026-12-13T13:53:00Z')])),3);
  assert.equal(day(run(two,[fresh,tr('EA200000002IN','2026-12-13T13:53:00Z','Delivered')])),0,'delivered ones do not count');
  assert.equal(run(two,[fresh]),'','never tracked and billed before the update: no date, so the widget says "not delivered"');
  assert.equal(run(two,[fresh,tr('EA200000002IN','rubbish')]),'');
  assert.equal(day(run([two[0],inv('b',TODAY,{tracking:'EA200000002IN'})],[fresh])),0,'billed the same day: not behind');
  assert.equal(day(run([two[0],inv('b','2026-12-09',{tracking:'EA200000002IN',dispatchDate:TODAY})],[fresh])),0,'sent the same day: not behind');
  assert.equal(run(two,[]),'','never imported');
});
T('Unit (v11): last month is cut at its own end (31 March vs February)',()=>{
  const c=makeCtx({Invoices:[inv('a','2027-02-28',{grandTotal:'100'}),inv('b','2027-02-01',{grandTotal:'50'}),inv('c','2027-01-31',{grandTotal:'7'}),inv('d','2027-03-31',{grandTotal:'10'})]});
  const n=c.widgetNumbers(c.widgetData(),'2027-03-31');
  assert.deepEqual(JSON.parse(JSON.stringify(n.prevMonth)),{n:2,amt:150});assert.deepEqual(JSON.parse(JSON.stringify(n.month)),{n:1,amt:10});
  const j=c.widgetNumbers(c.widgetData(),'2027-01-31');assert.equal(j.prevMonth.amt,0,'December 2026 has no bills here');assert.equal(j.month.amt,7);
});
T('Unit: To send window is today and the 6 days before, also across a month end',()=>{
  const c=makeCtx({Invoices:[inv('a','2026-12-26'),inv('b','2026-12-27'),inv('c','2027-01-01'),inv('d','2027-01-02')]});
  assert.equal(c.widgetNumbers(c.widgetData(),'2027-01-02').toSend,3,'27 Dec to 2 Jan');
  assert.equal(c._wDaysBefore('2026-03-01',6),'2026-02-23');
});
T('Unit: empty sheets give zeros, never an error',()=>{
  const c=makeCtx({});
  const n=JSON.parse(JSON.stringify(c.widgetNumbers(c.widgetData(),TODAY)));
  assert.deepEqual({sales:n.sales,toBill:n.toBill,toSend:n.toSend,ipPending:n.ipPending,yday:n.yday,month:n.month,prevMonth:n.prevMonth,waiting:n.waiting,ipUpdated:n.ipUpdated},
    {sales:{n:0,amt:0},toBill:{n:0,amt:0},toSend:0,ipPending:0,yday:{n:0,amt:0},month:{n:0,amt:0},prevMonth:{n:0,amt:0},waiting:{n:0,oldestDays:0},ipUpdated:''});
  assert.equal(n.days.length,7);assert.ok(n.days.every(x=>x.amt===0));
});
T('Unit: odd values (blank totals, text, huge numbers) do not break the totals',()=>{
  const c=makeCtx({Invoices:[inv('a',TODAY,{grandTotal:''}),inv('b',TODAY,{grandTotal:'abc'}),inv('c',TODAY,{grandTotal:'1e12'}),inv('d',TODAY,{grandTotal:'-50'}),inv('e',TODAY,{grandTotal:'10.105'})]});
  const n=c.widgetNumbers(c.widgetData(),TODAY);
  assert.equal(n.sales.n,5);assert.equal(n.sales.amt,10.11);
});

// ── integration: the link ──
T('Link: no key made yet -> refused; signed-in device makes a key; widget link then answers numbers only',()=>{
  const c=makeCtx(DATA());c.Date=class extends Date{constructor(...a){super(...(a.length?a:[NOW]));}static now(){return NOW.getTime();}};
  assert.equal(get(c,{action:'widget',k:'a'.repeat(48)}).error,'Not allowed');
  assert.deepEqual(get(c,{action:'widgetStatus',t:'good-token'}),{ok:true,on:false});
  const made=get(c,{action:'widgetKey',t:'good-token'});
  assert.ok(made.ok&&/^[a-f0-9]{48}$/.test(made.key),'48-character key');
  assert.ok(!JSON.stringify(c._props).includes(made.key),'only a fingerprint is stored, never the key');
  assert.deepEqual(get(c,{action:'widgetStatus',t:'good-token'}),{ok:true,on:true});
  const r=get(c,{action:'widget',k:made.key});
  assert.equal(r.ok,true);assert.equal(r.date,TODAY);assert.equal(r.sales.n,3);assert.equal(r.toBill.n,4);assert.equal(r.toSend,2);assert.equal(r.ipPending,3);
  assert.ok(/^\d{4}-\d{2}-\d{2}T/.test(r.at));
  const txt=JSON.stringify(r);
  ['Secret Name','98765','House ','111111111111','INV-','C6','EA'].forEach(s=>assert.ok(!txt.includes(s),'no customer details or references: '+s));
  assert.deepEqual(Object.keys(r).sort(),['at','date','days','ipPending','ipUpdated','month','ok','prevMonth','sales','toBill','toSend','waiting','yday']);
});
T('Link: a new key switches the old one off; Switch off stops it',()=>{
  const c=makeCtx(DATA());
  const k1=get(c,{action:'widgetKey',t:'good-token'}).key,k2=get(c,{action:'widgetKey',t:'good-token'}).key;
  assert.notEqual(k1,k2);
  assert.equal(get(c,{action:'widget',k:k1}).error,'Not allowed');assert.equal(get(c,{action:'widget',k:k2}).ok,true);
  assert.deepEqual(get(c,{action:'widgetOff',t:'good-token'}),{ok:true,on:false});
  assert.equal(get(c,{action:'widget',k:k2}).error,'Not allowed');
});

// ── security ──
T('Security: making, checking or switching off the key needs a signed-in device',()=>{
  const c=makeCtx(DATA());
  ['widgetKey','widgetStatus','widgetOff'].forEach(a=>{
    assert.ok(get(c,{action:a,t:'bad-token'}).authRequired,a+' with a bad token');
    const out=c.doGet({parameter:{action:a}});assert.ok(/Please update the app/.test(out.text),a+' with no token');
  });
  get(c,{action:'widgetKey',t:'good-token'});
  assert.ok(c._props.WIDGET_KEY_FP,'kept');
});
T('Security: the widget key cannot read sheets or do anything else',()=>{
  const c=makeCtx(DATA());const k=get(c,{action:'widgetKey',t:'good-token'}).key;
  // the widget key is not a device token
  assert.ok(get(c,{action:'readAll',t:k}).authRequired);
  assert.ok(get(c,{action:'read',sheet:'Invoices',t:k}).authRequired);
  // extra parameters on the widget link change nothing
  const r=get(c,{action:'widget',k,sheet:'Invoices',t:'good-token'});
  assert.deepEqual(Object.keys(r).sort(),['at','date','days','ipPending','ipUpdated','month','ok','prevMonth','sales','toBill','toSend','waiting','yday']);
});
T('Security: bad keys (empty, wrong length, injection, case) are refused',()=>{
  const c=makeCtx(DATA());const k=get(c,{action:'widgetKey',t:'good-token'}).key;
  [undefined,'',' ',k.toUpperCase(),k+'0',k.slice(1),"' OR 1=1 --",'<script>',k+'\n','a'.repeat(10000),{}].forEach(bad=>{
    assert.equal(get(c,{action:'widget',k:bad}).error,'Not allowed',String(bad).slice(0,20));
  });
});
T('Security: widget answer with a bad JSONP callback name is plain JSON, not code',()=>{
  const c=makeCtx(DATA());const k=get(c,{action:'widgetKey',t:'good-token'}).key;
  const out=c.doGet({parameter:{action:'widget',k,callback:'alert(1)//'}});
  assert.equal(out.mime,'json');assert.ok(out.text.startsWith('{'));
});
T('Security: a broken sheet gives an error message, not a crash or sheet contents',()=>{
  const c=makeCtx(DATA());const k=get(c,{action:'widgetKey',t:'good-token'}).key;
  c.SpreadsheetApp.openById=()=>{throw new Error('Service unavailable');};
  const r=get(c,{action:'widget',k});assert.equal(r.error,'Service unavailable');
});

let pass=0,fail=0;for(const t of tests){try{t.f();pass++;console.log('PASS',t.n);}catch(e){fail++;console.log('FAIL',t.n,'\n   ',e.message);}}
console.log(`\n${pass} passed, ${fail} failed`);process.exit(fail?1:0);
