// v15.51.0: every search box finds a customer from a pasted phone number, through one shared rule (vcPhoneFinds, vcFindTxt).
// Made-up numbers only. A new search box must be added to BOXES below, or the last test fails.
const {makeBackend,openApp,waitIdle}=require('./harness');
const assert=require('assert'),fs=require('fs'),path=require('path');
const NOW=Date.now(),MIN=6e4,iso=ms=>new Date(ms).toISOString(),ago=m=>iso(NOW-m*MIN),day=ago(3000).slice(0,10);
const W=s=>'\u202a'+s+'\u202c'; // the way WhatsApp copies a number
const U=i=>'63391234000'+i;
const al=(i,amount,payer)=>({id:'U'+U(i),utr:U(i),amount,txnAt:ago(90+i),payer,src:'sms'});
const cl=(i,amount,phone,x)=>({id:'C'+i,amount,price:Math.ceil(amount),createdAt:ago(110+i),phone,address:'',pin:'',status:'open',...x});
const rec=(i,c,x)=>({id:'U'+U(i),utr:U(i),claimId:c,...x});
const inv=(i,name,phone,wa,x)=>({id:'I'+i,invNo:'INV/2026-27/08'+i,invDate:day,grandTotal:1500+i,costPrice:700,isGST:true,shipping:0,shippingCost:60,dispatchMethod:'indiapost',invoiceStatus:'Active',custName:name,custPhone:phone,custWhatsapp:wa,custState:'Punjab',tracking:'EE12345678'+i+'IN',itemsArr:[],itemsSummary:'Cotton suit',updatedAt:day,invUpdatedAt:ago(3000),...x});
// The same customer (Asha) is saved in a different way in each place
const INVS=[inv(1,'Asha Verma','98765 00001',''),inv(2,'Asha Verma','','+91 98765 00001'),inv(3,'Asha Verma',W('+91 98765 00001'),''),inv(4,'Bina Rani','9123400002',''),
  inv(5,'Clara Smith','','+44 7889 171331'),inv(6,'Dipti Rao','+1 (780) 200\u20117293','')];
const CPN=INVS.slice(3).concat(INVS[0]).map((v,i)=>({id:'K'+i,code:'VC-TST'+i,name:v.custName,phones:[ '9123400002','447889171331','17802007293','9876500001'][i],amount:100,status:'active',invId:v.id,invNo:v.invNo,createdAt:ago(3000),activeAt:ago(3000),expiry:'2099-01-01',updatedAt:ago(3000)}));
CPN.push({...CPN[3],id:'K9',code:'VC-TST9',phones:'9000000009',name:'Esha'});
async function start(extra={},vp){
  const be=makeBackend(),d={inv:INVS,claims:[cl(1,1850,'9876500001'),cl(2,2449.93,'+919876500001'),cl(3,999,W('+91 98765 00001')),cl(4,1650,'9123400002'),cl(5,1200,'447889171331')],
    alerts:[al(1,1850,'ASHA V'),al(4,1650,'BINA R'),al(6,1501,'SOMEONE')],recs:[rec(1,'C1'),rec(4,'C4'),rec(6,'',{invId:'I1',invNo:INVS[0].invNo})],...extra};
  Object.assign(be.sheets,{PayClaims:d.claims,PayRecs:d.recs,BankAlerts:d.alerts,Invoices:d.inv,Coupons:CPN});
  const page=await openApp(be,{vc_pay_claims:d.claims,vc_pay_recs:d.recs,vc_bank_alerts:d.alerts,vc_inv:d.inv,vc_coupons:CPN,vc_prod:[],vc_s:{address:'A',phone:'9999999999',bizName:'T',upiId:'x@upi',upiName:'T'}});
  if(vp)await page.setViewportSize(vp);
  await page.waitForTimeout(1200);await waitIdle(page,60000);
  await page.evaluate(()=>{vcPayPromptCheck=()=>{};checkReviewPopup=()=>{};document.querySelectorAll('.modal-bg.open,.modal-overlay.open,[id$=-modal].open').forEach(x=>x.classList.remove('open'));});
  return page;
}
const tests=[];const T=(n,f,x,vp)=>tests.push({n,f:async()=>{const p=await start(x,vp);try{await f(p);assert.deepEqual(p.errors,[]);}finally{await p.close2();}}});
// Pastes for real: the text goes in through the box, as from the clipboard
const paste=async(p,sel,text)=>{const b=p.locator(sel);await b.evaluate(e=>{e.focus();e.value='';});await b.evaluate((e,t)=>{e.focus();document.execCommand('insertText',false,t);},text);await p.waitForTimeout(450);};

// Every way the owner may have the number 98765 00001
const WAYS={
  'WhatsApp copy, +91':W('+91 98765 00001'),'isolate marks':'\u2066+91 98765 00001\u2069','non-breaking spaces':'+91\u00a098765\u00a000001','thin spaces':'+91\u202f98765\u200900001',
  'soft hyphen and word joiner':'98765\u00ad00\u2060001','plain 10':'9876500001','5+5':'98765 00001','4-3-3':'9876-500-001','+91 joined':'+919876500001','91 without +':'919876500001','+91-':'+91-98765-00001','(+91)':'(+91) 98765 00001',
  '0 in front':'098765 00001','0091':'0091 98765 00001','+91 0':'+91 0 98765 00001','+91 (0)':'+91 (0) 98765 00001','091':'091-9876500001','dots':'98765.00001','en dash':'98765\u201300001','non-breaking hyphen':'98765\u201100001',
  'spaces and line around':' \n +91 98765 00001 \n','name and number':'Asha +91 98765 00001','label':'Mobile: 98765-00001','wa.me link':'https://wa.me/919876500001','tel link':'tel:+919876500001','trailing comma':'98765 00001,',
  'last 5':'00001','last 4':'0001','first 5':'98765','middle':'76500','+91 and first part':'+91 98765','0 and first part':'0 98765'};
const NOT=['98765 00009','+91 98765 00010','8876500001','+91 91234 98765','1','+','\u202a\u202c zz','<img src=x>','.*','(','0007','99999999999999999999999999','+44 7889 171332'];

T('Shared rule: each way of writing the number finds it, however it was saved',async p=>{
  const bad=await p.evaluate(([ways,W1])=>{const saved=['9876500001','98765 00001','+91 98765 00001','+919876500001','919876500001','09876500001','0091 9876500001',W1,'+91\u00a098765\u201100001',9876500001,919876500001],out=[];
    Object.entries(ways).forEach(([k,q])=>saved.forEach(s=>{if(!vcPhoneFinds(q,[s]))out.push(k+' / '+s);}));return out;},[WAYS,W('+91 98765 00001')]);
  assert.deepEqual(bad,[]);
});
T('Shared rule: other numbers and junk do not match, and nothing crashes',async p=>{
  const r=await p.evaluate(([not])=>({bad:not.filter(q=>vcPhoneFinds(q,['9876500001','+91 98765 00001'])),
    junk:[null,undefined,'',{},[],NaN,'\u202a\u202c','x'.repeat(200000),'9'.repeat(200000),'9 '.repeat(50000)].map(q=>vcPhoneFinds(q,['9876500001'])),
    stored:[null,undefined,[null,undefined,'',{},'abc','-']].map(s=>vcPhoneFinds('9876500001',s)),
    code:vcPhoneFinds('9198',['+919876500001']),lead:vcPhoneFinds('00001',['9876511111'])}),[NOT]);
  assert.deepEqual(r.bad,[]);assert.ok(r.junk.every(x=>x===false));assert.ok(r.stored.every(x=>x===false));assert.equal(r.code,false);assert.equal(r.lead,false);
});
T('Shared rule: foreign numbers with +, 00, brackets, a home 0 and WhatsApp hyphens',async p=>{
  const r=await p.evaluate(W1=>{const uk=['+44 7889 171331','447889171331','07889 171331'],ca=['+1 (780) 200-7293','17802007293','780 200 7293'],sg=['+65 8123 4567','81234567'],bad=[];
    const chk=(qs,ss)=>qs.forEach(q=>ss.forEach(s=>{if(!vcPhoneFinds(q,[s]))bad.push(q+' / '+s);}));
    chk([W1,'+44 7889 171331','0044 7889 171331','+44 (0)7889 171331','07889 171331','7889171331','171331'],uk);chk(['+1 (780) 200\u20117293','\u202a+1 (780) 200\u20117293\u202c','17802007293','(780) 200-7293','2007293'],ca);chk(['+65 8123 4567','8123 4567'],sg);
    return{bad,cross:vcPhoneFinds('+44 7889 171331',ca.concat(sg))};},W('+44 7889 171331'));
  assert.deepEqual(r,{bad:[],cross:false});
});
T('Text rule: a pasted name, bill or product with hidden marks still matches',async p=>{
  assert.deepEqual(await p.evaluate(()=>[vcFindTxt('\u202aAsha\u00a0 Verma\u202c '),vcFindTxt(null),vcFindTxt(12),vcFindTxt(' \u200e ')]),['asha verma','','12','']);
});

// ── every box, by pasting ──
// open: how to reach the box. count: the rows shown. want: rows that belong to Asha, Clara, Canada (null = no phone there). all: rows with no search.
const cnt=(p,s)=>p.locator(s).count();
const BOXES={
  'sales-search':{open:p=>p.evaluate(()=>{showPage('sales');renderSales();}),count:p=>p.evaluate(()=>salesFiltered.length),asha:3,clara:1,canada:1,name:3},
  'pp-q':{open:p=>p.evaluate(()=>showSubPage('payments')),count:p=>p.evaluate(()=>{const t=document.querySelector('#pp-found .card-title');return t?parseInt(t.textContent)||0:-1;}),asha:4,clara:1,canada:0,name:2},
  'trk-q':{open:p=>p.evaluate(()=>{showSubPage('tracking');_trkF='All';renderTrackingPage();}),count:p=>p.evaluate(()=>invoices.filter(i=>vcTrkFinds(i,_trkQ)).length),asha:3,clara:1,canada:1,name:3},
  'vc-cpn-q':{open:p=>p.evaluate(()=>showSubPage('coupons')),count:p=>p.evaluate(()=>{const m=document.getElementById('vc-cpn-page').textContent.match(/Found \((\d+)\)/);return m?+m[1]:-1;}),asha:1,clara:1,canada:1,name:1},
  'vc-cust-q':{open:async p=>{await p.evaluate(()=>showSubPage('coupons'));await p.evaluate(()=>{document.getElementById('cpn-cust').open=true;vcCustRenderList();});},count:p=>cnt(p,'#vc-cust-list .list-row'),asha:1,clara:1,canada:1,name:1},
  // no customer numbers here: only the hidden marks matter (their own tests are below)
  'inv-search':null,'da-find':null,'iname-':null,
  'pk-q':null}; // choosing a payment for a bill: pasted numbers are tried in test_pay_pick_v853.js
for(const [id,b] of Object.entries(BOXES).filter(x=>x[1]))for(const [vn,vp] of [['phone',{width:390,height:844}],['computer',{width:1366,height:768}]])
  T('Box '+id+' ('+vn+'): the number in every form, foreign numbers, a wrong number, a pasted name',async p=>{
    await b.open(p);await p.waitForTimeout(500);assert.equal(await cnt(p,'#'+id),1,'box is there');
    const got={},see=async(k,t)=>{await paste(p,'#'+id,t);got[k]=await b.count(p);},want={};
    const ways=vn==='phone'?Object.entries(WAYS):Object.entries(WAYS).slice(0,1);
    for(const [k,t] of ways){await see(k,t);want[k]=['first 5','middle','+91 and first part','0 and first part','last 4','last 5'].includes(k)?got[k]>=b.asha?got[k]:b.asha:b.asha;}
    await see('UK',W('+44 7889 171331'));want.UK=b.clara;await see('Canada',W('+1 (780) 200\u20117293'));want.Canada=b.canada;
    await see('wrong',W('+91 98765 00099'));want.wrong=0;await see('name',W('Asha'));want.name=b.name;
    assert.deepEqual(got,want);
  },undefined,vp);
T('Payments: the exact case he sent, a received payment saved with 91, pasted from WhatsApp',async p=>{
  await p.evaluate(()=>showSubPage('payments'));await p.waitForTimeout(500);await paste(p,'#pp-q',W('+91 91234 00002'));
  assert.match(await p.innerText('#pp-found'),/1 found[\s\S]*1,650[\s\S]*Received/);
});
T('Payments: amounts, reference, bill number and hidden marks around them',async p=>{
  await p.evaluate(()=>showSubPage('payments'));await p.waitForTimeout(500);
  for(const [t,re] of [[W('₹2,449.93'),/1 found[\s\S]*2,449/],[W('633912340004'),/1 found[\s\S]*1,650/],[W('INV/2026-27/081'),/1 found/],[W(''),/Received, to bill/]]){await paste(p,'#pp-q',t);assert.match(await p.innerText('#vc-pay-body'),re,JSON.stringify(t));}
});
T('Sales and Tracking: a tracking number copied with marks, spaces or hyphens',async p=>{
  const r=await p.evaluate(()=>['\u202aEE123456784IN\u202c','EE 123 456 784 IN','ee-123456784-in','EE\u00a0123456784\u00a0IN'].map(q=>[invoices.filter(i=>vcShFinds(i,q)).length,invoices.filter(i=>vcTrkFinds(i,q)).length]));
  assert.deepEqual(r,Array(4).fill([1,1]));
});
T('Inventory, dropship articles and the bill\'s name search: a pasted name with hidden marks',async p=>{
  const r=await p.evaluate(()=>{const q='\u202aPink\u00a0Phulkari\u202c';
    inventory.push({prodNo:901,name:'Pink Phulkari',qty:3,sellPrice:100},{prodNo:902,name:'Blue\u00a0Silk\u200e',qty:3,sellPrice:100});
    dsArticles.push({id:'D1',n:1,name:'Pink Phulkari',cost:10,price:20,createdAt:'2026-01-01'});
    const f=v=>{document.getElementById('inv-search').value=v;renderInventory();return document.getElementById('inv-list').textContent;};
    return{ns:[_nsMatches(1,q).inStock.length,_nsMatches(1,'blue silk').inStock.length],da:daMatches(q).length,inv:[/Pink Phulkari/.test(f(q)),/Blue/.test(f(q)),/Blue/.test(f('blue silk'))]};});
  assert.deepEqual(r,{ns:[1,1],da:1,inv:[true,false,true]});
});
T('Speed: 3,000 bills searched by a pasted number in well under a second',async p=>{
  const ms=await p.evaluate(q=>{const l=[];for(let i=0;i<3000;i++)l.push({...invoices[0],custPhone:'+91 '+(9000000000+i)});const t=performance.now();for(let k=0;k<3;k++)l.filter(i=>vcShFinds(i,q));return(performance.now()-t)/3;},W('+91 98765 00001'));
  assert.ok(ms<300,'took '+ms);
});
// ── guard ──
tests.push({n:'Guard: every search box in the app is in this test, and uses the shared rule',f:async()=>{
  const src=fs.readFileSync(process.env.APP||path.join(__dirname,'..','index.html'),'utf8').replace(/<!--[\s\S]*?-->/,'');
  const boxes=[...src.matchAll(/<input\b(?:[^>]|=>)*?>/g)].map(m=>m[0]).filter(t=>/type="search"|placeholder="[^"]*(search|find)|id="[^"]*search/i.test(t)).map(t=>(t.match(/id="([^"$]*)/)||[])[1]||t.slice(0,120));
  assert.deepEqual([...new Set(boxes)].sort(),Object.keys(BOXES).sort());
  const fn=n=>{const i=src.indexOf('function '+n+'(');assert.ok(i>0,n);return src.slice(i,src.indexOf('\nfunction ',i+10));};
  ['payFind','vcShFinds','cpnCustSearch','vcCpnRenderPage'].forEach(n=>assert.match(fn(n),/vcPhoneFinds\(/,n));
  ['payFind','vcShFinds','vcTrkFinds','cpnCustSearch','vcCpnRenderPage','renderSales','renderInventory','_nsMatches','daMatches'].forEach(n=>assert.match(fn(n),/vcFindTxt\(/,n));
}});
(async()=>{let bad=0;const only=process.env.ONLY;for(const t of tests){if(only&&!t.n.includes(only))continue;try{await t.f();console.log('PASS',t.n);}catch(e){bad++;console.log('FAIL',t.n,'\n   ',String(e.message).slice(0,1500));}}
  console.log(bad?bad+' FAILED':'ALL PASSED');process.exit(bad?1:0);})();
