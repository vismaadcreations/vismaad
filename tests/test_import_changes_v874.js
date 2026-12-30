// v15.74.0: Tracking page: one line says how many parcels changed in the last India Post import; a tap shows which and what. Made-up data only.
const {makeBackend,openApp,waitIdle}=require('./harness');const assert=require('assert');const path=require('path');
const XLSX_LOCAL=path.join(__dirname,'vendor','xlsx.full.min.js');
const NOW=Date.now(),DAY=864e5,iso=m=>new Date(m).toISOString(),D=n=>iso(NOW-n*DAY+330*6e4).slice(0,10),X='"><img src=x onerror=window.hk=1>',J=x=>JSON.parse(JSON.stringify(x));
const ind=n=>{const[y,m,d]=D(n).split('-');return d+'/'+m+'/'+y;},no=i=>'EE4182'+(99000+i)+'IN';
const inv=(i,name,o)=>({id:'I'+i,invNo:'INV/2026-27/'+String(100+i),invDate:D(3),grandTotal:1500,shipping:80,shippingCost:107,discount:0,invoiceStatus:'Active',custName:name||'Buyer '+i,custPhone:'98765432'+(10+i%80),custState:'Punjab',channel:'WhatsApp',dispatchMethod:'indiapost',tracking:no(i),itemsArr:[{id:1,desc:'Cotton Suit',hsn:'540754',qty:1,unitPrice:1500}],updatedAt:iso(NOW-36e5),invUpdatedAt:iso(NOW-36e5),...o});
const td=o=>({status:'In Transit',bookedAt:'Patiala HO',bookedOn:D(3),destination:'Moga SO',lastEvent:'Item Dispatched',lastEventTime:iso(NOW-2*DAY),lastEventLocation:'Patiala RMS',scans:'',tariff:107,updatedAt:iso(NOW-DAY*2),...o});
const HDR=['Article Number','Service Type','Booked On','Booking Office','Destination','Status','Latest Event','Latest Event On','Latest Location','Tariff','Booking Ref'];
const R=(i,st,ev,loc,o={})=>[no(i),'Parcel',o.bk||ind(3)+' 11:53:13','Patiala HO','Moga SO',st,ev,o.on||ind(0)+' 00:30:00',loc,o.tar===undefined?'₹107.00':o.tar,'1'];
const same=i=>R(i,'In Transit','Item Dispatched','Patiala RMS',{on:(()=>{const t=new Date(NOW-2*DAY+330*6e4).toISOString();return t.slice(8,10)+'/'+t.slice(5,7)+'/'+t.slice(0,4)+' '+t.slice(11,19);})()});
async function start(INV,TD,vp,o={}){
  const be=o.be||makeBackend();if(!o.be){be.sheets.Invoices=J(INV);be.sheets.Tracking=Object.entries(J(TD)).map(([id,v])=>({id,...v}));}
  const p=await openApp(be,o.blank?{}:{vc_inv:J(INV),vc_tracking:J(TD)});
  await p.route(/cdn\.sheetjs\.com/,r=>r.fulfill({path:XLSX_LOCAL,headers:{'Content-Type':'application/javascript','Access-Control-Allow-Origin':'*'}}));
  await p.setViewportSize(vp||{width:390,height:844});await p.waitForTimeout(1300);await waitIdle(p,60000);
  await p.evaluate(()=>{checkReviewPopup=()=>{};checkFollowupPopup=()=>{};document.querySelectorAll('.modal-bg.open').forEach(x=>x.classList.remove('open'));showSubPage('tracking');});await p.waitForTimeout(300);
  return{p,be};
}
const imp=async(p,rows)=>{await p.evaluate(async([h,rows])=>{await new Promise(r=>ensureXLSX(r));const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([h].concat(rows)),'S');await vcIpImportFile(new File([XLSX.write(wb,{type:'array',bookType:'xlsx'})],'res.xlsx'),{auto:false});},[HDR,rows]);await p.waitForTimeout(250);};
const box=p=>p.locator('#ipt-chg').innerText().then(t=>t.replace(/\s+/g,' ').trim());
const head=p=>p.locator('#ipt-chg .ic-h');
const tests=[],T=(n,f)=>tests.push({n,f});
const FIVE=[1,2,3,4,5,6].map(i=>inv(i)),TD5=Object.fromEntries([1,2,3,4,5,6].map(i=>[no(i),td()]));

T('Nothing moved: one line, nothing to open; the old green box and "Last updated" are gone',async()=>{
  const{p}=await start(FIVE,TD5);try{
    assert.match(await box(p),/^Last updated 2 days ago$/,'before the first import');
    await imp(p,[1,2,3,4,5,6].map(same));
    assert.match(await box(p),/^No parcel has moved \d{1,2}:\d\d [ap]m$/);assert.equal(await p.locator('#ipt-chg button').count(),0);assert.equal(await p.locator('#ipt-done').count(),0);
    assert.doesNotMatch(await p.locator('#ipt-card').innerText(),/records?,|Imported at/);
    await p.evaluate(()=>showSubPage('sales')).catch(()=>{});await p.evaluate(()=>showSubPage('tracking'));assert.match(await box(p),/^No parcel has moved/,'after leaving and coming back');
    assert.deepEqual(p.errors,[]);
  }finally{await p.close2();}
});
for(const[l,vp]of[['small phone',{width:360,height:640}],['phone',{width:390,height:844}],['laptop',{width:1366,height:800}]])T('A few changed ('+l+'): count, needs you first, old and new words, a tap opens the bill',async()=>{
  const{p}=await start([inv(1),inv(2,'Harpreet Kaur Sandhu of Bathinda Cantt'),inv(3),inv(4),inv(5)],{...TD5,[no(3)]:undefined,[no(5)]:td({status:'Delivered',deliveredOn:D(1)})},vp);try{
    await imp(p,[same(1),R(2,'In Transit','Addressee absent','Delivery Centre Mohali'),R(3,'In Transit','Item Booked','Patiala HO'),R(4,'Delivered','Item Delivered (Addressee)','Moga SO'),R(5,'Delivered','Item Delivered','Moga SO')]);
    assert.match(await box(p),/^3 parcels changed · 1 needs you \d{1,2}:\d\d [ap]m ?›$/);assert.equal(await p.locator('.ic-r').count(),0,'closed to begin with');
    assert.ok((await p.locator('#ipt-chg').boundingBox()).height<64,'one line');
    assert.equal(await head(p).getAttribute('aria-expanded'),'false');await head(p).click();assert.equal(await head(p).getAttribute('aria-expanded'),'true');
    const r=(await p.locator('.ic-r').allInnerTexts()).map(t=>t.replace(/\s+/g,' ').trim());assert.equal(r.length,3);
    assert.match(r[0],/Harpreet.*Left Patiala → Addressee absent · Mohali/);assert.match(r[1],/Left Patiala → Delivered in Moga/);assert.match(r[2],/Not scanned yet → Posted from Patiala/);assert.match(r.join(),/\b102\b/);
    assert.equal(await p.evaluate(()=>[...document.querySelectorAll('#ipt-chg,#ipt-chg .ic-h,#ipt-chg .ic-r')].filter(e=>e.scrollWidth>e.clientWidth+1).length),0,'nothing cut off');
    assert.ok(await p.evaluate(()=>[...document.querySelectorAll('#ipt-chg button')].every(b=>b.getBoundingClientRect().height>=42)),'easy to tap');
    await p.locator('.ic-r').first().click();await p.waitForTimeout(400);assert.match(await p.evaluate(()=>document.body.innerText),/INV\/2026-27\/102/);
    assert.deepEqual(p.errors,[]);
  }finally{await p.close2();}
});
T('Many changed: four lines with counts, one open at a time, the size does not grow with the orders',async()=>{
  const n=130,I=Array.from({length:n},(_,i)=>inv(i+1)),K=Object.fromEntries(I.map((_,i)=>[no(i+1),td()]));
  const{p}=await start(I,K);try{
    await imp(p,I.map((_,k)=>{const i=k+1;return i<=2?R(i,'In Transit','Item Returned to sender','Jaipur RMS'):i<=7?R(i,'In Transit','Out for Delivery','Ludhiana SO'):i<=14?R(i,'Delivered','Item Delivered','Moga SO'):R(i,'In Transit','Item Received','Delhi NSH');}));
    assert.match(await box(p),/^130 parcels changed · 2 need you/);await head(p).click();
    assert.deepEqual((await p.locator('.ic-g').allInnerTexts()).map(t=>t.replace(/\s+/g,' ').replace(/ ?›/,' ›').trim()),['Needs you 2 ›','Out for delivery 5 ›','Delivered 7 ›','Moved 116 ›']);
    assert.equal(await p.locator('.ic-r').count(),0);assert.ok((await p.locator('#ipt-chg').boundingBox()).height<260);
    await p.locator('.ic-g').nth(1).click();assert.equal(await p.locator('.ic-r').count(),5);assert.match(await p.locator('.ic-r').first().innerText(),/Out for delivery in Ludhiana/);
    await p.locator('.ic-g').nth(3).click();assert.equal(await p.locator('.ic-r').count(),50);await p.locator('#ipt-chg .vc-ln').click();assert.equal(await p.locator('.ic-r').count(),100);await p.locator('#ipt-chg .vc-ln').click();assert.equal(await p.locator('.ic-r').count(),116);assert.equal(await p.locator('#ipt-chg .vc-ln').count(),0);
    await p.locator('.ic-g').nth(3).click();assert.equal(await p.locator('.ic-r').count(),0);await head(p).click();assert.equal(await p.locator('.ic-g').count(),0);
    assert.deepEqual(p.errors,[]);
  }finally{await p.close2();}
});
T('The same file again keeps the list; a later import with one change shows only that one',async()=>{
  const{p}=await start(FIVE,TD5);try{
    const a=[R(1,'In Transit','Item Received','Delhi NSH'),R(2,'In Transit','Item Received','Ambala RMS')].concat([3,4,5,6].map(same));
    await imp(p,a);assert.match(await box(p),/^2 parcels changed/);const s=await p.evaluate(n=>tdGet(n).chg,no(1));
    await imp(p,a);assert.match(await box(p),/^2 parcels changed/);assert.equal(await p.evaluate(n=>tdGet(n).chg,no(1)),s);
    await imp(p,[R(1,'In Transit','Out for Delivery','Moga SO')].concat(a.slice(1)));assert.match(await box(p),/^1 parcel changed \d/);
    await head(p).click();assert.match(await p.locator('.ic-r').innerText(),/Reached Delhi → Out for delivery in Moga/);
    assert.deepEqual(p.errors,[]);
  }finally{await p.close2();}
});
T('An earlier day\'s changes are not shown as new',async()=>{
  const st=iso(NOW-2*DAY),chg=JSON.stringify([st,'Item Booked','Patiala HO','In Transit']);
  const{p}=await start(FIVE,{...TD5,[no(1)]:td({chg,updatedAt:st})});try{
    assert.match(await box(p),/^1 parcel changed 2 days ago ?›$/);await imp(p,[1,2,3,4,5,6].map(same));assert.match(await box(p),/^No parcel has moved/);
  }finally{await p.close2();}
});
T('The phone shows the same after a sync, and keeps it after the next sync',async()=>{
  const a=await start(FIVE,TD5,{width:1366,height:800});let b;try{
    await imp(a.p,[R(1,'In Transit','Out for Delivery','Moga SO'),same(2)]);await a.p.waitForFunction(()=>_trkUploadPending===0,null,{timeout:20000});await a.p.waitForTimeout(400);
    assert.ok(a.be.sheets.Tracking.find(r=>r.id===no(1)).chg);
    b=await start(0,0,null,{be:a.be,blank:true});assert.match(await box(b.p),/^1 parcel changed/);await head(b.p).click();assert.match(await b.p.locator('.ic-r').innerText(),/Left Patiala → Out for delivery in Moga/);
    await b.p.evaluate(()=>syncAll(true));await waitIdle(b.p,60000);assert.match(await box(b.p),/^1 parcel changed/);assert.equal(await b.p.locator('.ic-r').count(),1,'stays open during a sync');
    assert.deepEqual(b.p.errors,[]);
  }finally{await a.p.close2();if(b)await b.p.close2();}
});
T('Not a change: still not scanned, N/A, blank event, delivered before, delivered parcel said to be moving. A second try at the same place is one',async()=>{
  const g={bk:'01/01/2001 00:00:00'},{p}=await start([1,2,3,4,5,6,7].map(i=>inv(i)),{...TD5,[no(1)]:undefined,[no(4)]:td({status:'Delivered',lastEvent:'',deliveredOn:D(1)}),[no(5)]:td({status:'Delivered',deliveredOn:D(1)}),[no(6)]:td({lastEvent:'Out for Delivery',lastEventLocation:'Moga SO',lastEventTime:iso(NOW-DAY)})});try{
    await imp(p,[R(1,'In Transit','Item Booked','INDIA',{...g,on:g.bk}),R(2,'N/A','N/A','N/A'),R(3,'In Transit','',''),R(4,'Delivered','Item Delivered','Moga SO'),R(5,'In Transit','Item Received','Delhi NSH')]);
    assert.match(await box(p),/^No parcel has moved/);
    await imp(p,[R(6,'In Transit','Out for Delivery','Moga SO')]);assert.match(await box(p),/^1 parcel changed/);await head(p).click();assert.match(await p.locator('.ic-r').innerText(),/Out for delivery in Moga → Out for delivery in Moga again/);
    await imp(p,[R(1,'In Transit','Item Booked','Patiala HO')]);assert.equal(await p.locator('.ic-r').count(),0,'a new import starts closed');await head(p).click();assert.match(await p.locator('#ipt-chg').innerText(),/Not scanned yet[\s\S]*Posted from Patiala/);
    assert.deepEqual(p.errors,[]);
  }finally{await p.close2();}
});
T('Which events need you; a bill marked delivered or cancelled never does',async()=>{
  const{p}=await start(FIVE,TD5);try{
    const r=await p.evaluate(()=>['Addressee absent','Door Locked','Item Returned to Sender','Refused','Insufficient Address','Addressee cannot be located','Unclaimed','Item not delivered','Undelivered','Item On Hold','Item Received','Item Dispatched','Item Bagged','Item Booked','Out for Delivery','Item Delivered (Addressee)',''].map(e=>_vcIpProblem(e)?1:0).join(''));
    assert.equal(r,'11111111110000000');
    assert.deepEqual(await p.evaluate(()=>[_vcChgOf({chg:'junk'}),_vcChgOf({chg:'[1]'}),_vcChgOf({chg:'["x","a","b","c"]'}),_vcChgOf({}),_vcChgOf(null),_vcChgClean('{"a":1}')]),[null,null,null,null,null,'']);
    await p.evaluate(()=>{invoices[0].deliveredManual=true;invoices[1].invoiceStatus='Cancelled';});
    await imp(p,[1,2,3].map(i=>R(i,'In Transit','Addressee absent','Moga SO')));assert.match(await box(p),/^3 parcels changed · 1 needs you/);
  }finally{await p.close2();}
});
T('Shipping costs and missing tariffs from the import are inside; a parcel with no bill still shows; bad text stays text',async()=>{
  const{p}=await start([inv(1,X,{shippingCost:50}),inv(2)],{[no(1)]:td({lastEvent:X}),[no(2)]:td({tariff:''})});try{
    await imp(p,[R(1,'In Transit','Weird '+X,X),R(2,'In Transit','Item Received','Delhi NSH',{tar:'N/A'}),R(9,'In Transit','Item Received','Delhi NSH')]);
    assert.match(await box(p),/^3 parcels changed/);assert.doesNotMatch(await box(p),/shipping cost|tariff/);await head(p).click();
    const t=await box(p);assert.match(t,/1 shipping cost updated/);assert.match(t,/1 with no tariff/);assert.match(t,/No bill/);assert.match(t,/<img src=x/);assert.equal(await p.evaluate(()=>window.hk),undefined);
    assert.deepEqual(p.errors,[]);
  }finally{await p.close2();}
});
(async()=>{let bad=0,i=0;const only=process.argv[2],l=tests.filter(t=>!only||t.n.includes(only));await Promise.all([0,1,2].map(async()=>{while(i<l.length){const t=l[i++];try{await t.f();console.log('PASS',t.n);}catch(e){bad++;console.log('FAIL',t.n,'\n   ',e.message.split('\n').slice(0,8).join('\n    '));}}}));
console.log(`\n${l.length-bad} passed, ${bad} failed`);process.exit(bad?1:0);})();
