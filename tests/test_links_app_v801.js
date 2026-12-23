// v15.2.0: link lines in the dispatch and delivered messages, coupon start, scans kept, key handling.
const {makeBackend,openApp,waitIdle,writes}=require('./harness');
const assert=require('assert'),crypto=require('crypto'),path=require('path');
const XLSX_LOCAL=path.join(__dirname,'vendor','xlsx.full.min.js');
const KEY='ab'.repeat(24),SITE='https://vismaadcreations.github.io/vismaad/';
const sha=s=>crypto.createHash('sha256').update(s,'utf8').digest('hex');
const link=(k,id)=>SITE+k+'/?'+id+'.'+sha('link:'+KEY+':'+k+':'+id).slice(0,16);
const NOW=Date.now(),iso=ms=>new Date(ms).toISOString(),D=n=>iso(NOW-n*864e5).slice(0,10),T0=iso(NOW-3600e3);
const inv=(id,trk,x)=>Object.assign({id,invNo:'VC/'+id,invDate:D(8),isGST:true,grandTotal:2100,costPrice:900,shippingCost:118,shipping:0,custName:'Asha Rani',custWhatsapp:'9876543210',custPhone:'9876543210',custAddress:'12 Mall Road',
  dispatchMethod:'indiapost',dispatchDate:'2026-12-22',tracking:trk,invoiceStatus:'Active',itemsArr:[{id:1,desc:'Suit',qty:1,unitPrice:2100,costPrice:900}],updatedAt:T0,invUpdatedAt:T0},x||{});
const INVS=[inv('1797140074492000531','CP111111111IN'),inv('2002','CP222222221IN, 7D132636790',{custWhatsapp:'9876543222',custPhone:''}),inv('3003','CP333333333IN',{custWhatsapp:'9876543233',custPhone:''})];
const cpn=(id,invId,x)=>Object.assign({id,invId,invNo:'VC/'+invId,name:'Asha Rani',phones:'9876543210',amount:75,status:'active',code:'VC-75-ABCD',expDate:'',updatedAt:T0},x||{});
const DEL={CP111111111IN:{status:'Delivered',deliveredOn:'2026-12-28',updatedAt:T0}};
const tests=[];const T=(n,f)=>tests.push({n,f});
async function start(o={}){
  const be=makeBackend();be.keyAsks=0;const g=be.handleGet;
  be.handleGet=u=>{const p=new URL(u).searchParams;if(p.get('action')==='linkKey'){be.keyAsks++;return{status:200,body:p.get('callback')+'('+JSON.stringify(o.keyAnswer||{ok:true,key:KEY})+')'};}return g(u);};
  const invs=(o.inv||INVS).map(x=>Object.assign({},x)),td=o.td||{},cp=o.cpn||[];
  be.sheets.Invoices=invs;be.sheets.Tracking=Object.entries(td).map(([k,v])=>Object.assign({id:k},v));be.sheets.Coupons=cp;
  const page=await openApp(be,Object.assign({vc_inv:invs,vc_tracking:td,vc_coupons:cp},o.nokey?{}:{vc_link_key:KEY},o.seed||{}));
  if(o.vp)await page.setViewportSize(o.vp);
  await page.route(/cdn\.sheetjs\.com/,r=>r.fulfill({path:XLSX_LOCAL,headers:{'Content-Type':'application/javascript','Access-Control-Allow-Origin':'*'}}));
  await page.waitForTimeout(1500);await waitIdle(page,60000);
  await page.evaluate(()=>{window._opened=[];window.open=u=>{window._opened.push(u);return{}};});
  return{be,page};
}
const run=(n,o,f)=>T(n,async()=>{const x=await start(o);try{await f(x.page,x.be);assert.deepEqual(x.page.errors,[]);}finally{await x.page.close2();}});
const text=u=>new URL(u).searchParams.get('text');
const NOPOP={vc_review_popup_seen:['CP111111111IN','CP222222221IN','7D132636790','CP333333333IN']};

run('SHA-256 matches the standard one, long and Punjabi text too',{},async p=>{for(const s of['','abc','a'.repeat(55),'a'.repeat(56),'a'.repeat(64),'x'.repeat(300),'ਪੰਜਾਬੀ ₹75'])assert.equal(await p.evaluate(x=>vcSha256Hex(x),s),sha(s));});
run('Dispatch message: exactly the approved text',{},async p=>{
  const m=await p.evaluate(()=>{const i=invoices.find(x=>x.id==='1797140074492000531');return buildTrackingMessage(['CP111111111IN'],i.custName,'2026-12-22','indiapost',null,vcTrackLink(i))});
  assert.equal(m,'Dear Asha Rani,\n\nYour order has been dispatched.\n\nTracking No: CP111111111IN\n\nTrack at www.indiapost.gov.in (Track Consignment) using number: CP111111111IN\nFollow your parcel here: '+link('t','1797140074492000531')+'\nExpected delivery between 26 and 31 Dec 2026.\n\nWe request you to record a short video while opening your package. It is the only way we can assist you with refund or exchange requests in case of missing or defective products.\n\nVismaad Creations');});
run('Without the key every message is exactly as before',{nokey:1,keyAnswer:{error:'x'},td:DEL,cpn:[cpn('C1','1797140074492000531')],seed:NOPOP},async p=>{
  const r=await p.evaluate(()=>{const i=invoices.find(x=>x.id==='1797140074492000531');return[buildTrackingMessage(['CP111111111IN'],'A','2026-12-22','indiapost',null,vcTrackLink(i)),buildFollowupTrackingMessage(['CP2'],['CP1','CP2'],'A','indiapost',null,vcTrackLink(i)),getFestivalMessage('delivery_review','A',undefined,i,'CP111111111IN',1,1)]});
  for(const m of r)assert(!/https:|gift|Follow/.test(m));assert(r[1].endsWith('Track at www.indiapost.gov.in (Track Consignment)\n\nVismaad Creations'));});
run('Share screen sends the link; two parcels say "parcels"; extra package message has it too',{},async p=>{
  const u=await p.evaluate(()=>{const i=invoices.find(x=>x.id==='2002');openShareModal(i);shareTrackingWhatsApp();return window._opened});
  assert(text(u[0]).includes('Follow your parcels here: '+link('t','2002')+'\nExpected'));assert(u[0].startsWith('https://wa.me/919876543222?'));
  const f=await p.evaluate(()=>buildFollowupTrackingMessage(['7D132636790'],['CP222222221IN','7D132636790'],'A','indiapost',null,vcTrackLink(invoices.find(x=>x.id==='2002'))));
  assert(f.endsWith('Track at www.dtdc.in\nFollow your parcels here: '+link('t','2002')+'\n\nVismaad Creations'));});
run('Key: fetched once, kept, and a bad one is refused',{nokey:1},async(p,be)=>{await p.waitForFunction(()=>_vcLinkKey(),null,{timeout:9000});await p.evaluate(()=>vcLinkKeyFetch());assert.equal(be.keyAsks,1);
  await p.evaluate(()=>{lsSet('vc_link_key','javascript:1')});assert.equal(await p.evaluate(()=>vcTrackLink(invoices[0])),'');});
run('Delivered messages never carry a coupon, whatever state it is in; no "!."',{td:DEL,seed:NOPOP},async p=>{
  const r=await p.evaluate(()=>{const i=invoices.find(x=>x.id==='1797140074492000531');i.dispatchDate='2026-12-22';const b={id:'C1',invId:i.id,amount:75,code:'VC-75-ABCD',status:'active'};
    return[{},{status:'offered',code:''},{sentAt:new Date().toISOString(),expDate:'2099-01-01',giftTrk:'CP111111111IN'},{special:true,code:'VC-S75-ABCD'}].map(x=>{coupons=[Object.assign({},b,x)];return getFestivalMessage('delivery_review',i.custName,undefined,i,'CP111111111IN',1,1)})});
  for(const m of r)assert.equal(m,'Hi Asha Rani,\n\nWe noticed that your order has been delivered — 3 days ahead of schedule! We hope you are happy with your purchase! Do let us know if you have any questions or need any assistance.\n\nVismaad Creations');});
for(const [w,h] of[[390,844],[1280,800]])run('Delivered pop-up, list, menu and Send All at '+w+' px: no coupon, and sending leaves the coupon alone',{td:DEL,cpn:[cpn('C1','1797140074492000531')],vp:{width:w,height:h}},async p=>{
  await p.waitForSelector('#review-popup.open',{timeout:9000});const box=p.locator('#review-popup-content');assert(!/coupon|scratch|₹75/i.test(await box.innerText()));assert(!/gift|\/g\//.test(text(await box.locator('a').getAttribute('href'))));
  await p.context().route(/wa\.me/,r=>r.abort());await box.locator('a').click();await p.waitForTimeout(400);
  await p.evaluate(()=>{vcSendDeliveredMsg('1797140074492000531');msgLog=[];lsSet('vc_msg_log',[]);showSubPage('outreach');_reviewDateFilter='all';renderOutreachPage();bulkSendReviews()});
  const o=await p.evaluate(()=>window._opened);assert.equal(o.length,2);assert(o.every(u=>!/gift|\/g\/|VC-/.test(text(u))));const c=await p.evaluate(()=>vcCpnGet('C1'));assert(!c.sentAt&&!c.expDate);});
const TAIL=(exp,l)=>'\n\nScratch to see it: '+l+'\nValid till '+exp+' on orders of ₹1,500 or more.\nJust share this code when you order.\n\nVismaad Creations';
run('Coupon message: exactly the approved text, amount and code hidden, 30 days start; Resend keeps link, code and date',{cpn:[cpn('C1','1797140074492000531',{status:'offered',code:''})]},async p=>{
  await p.evaluate(()=>vcCpnCreate('C1'));assert.match(await p.locator('#vc-cpn-made').innerText(),/₹75 for Asha/);await p.evaluate(()=>vcCpnSend('C1'));
  const a=await p.evaluate(()=>({c:Object.assign({},vcCpnGet('C1')),e:cpnDmy(vcCpnGet('C1').expDate),want:cpnAddDays(today(),30)}));assert.equal(a.c.expDate,a.want);assert(a.c.sentAt);
  await p.evaluate(()=>vcCpnSend('C1'));const o=await p.evaluate(()=>window._opened);assert.equal(o.length,2);
  for(const u of o)assert.equal(text(u),'Hi Asha Rani,\n\nThank you for shopping with Vismaad Creations! As a thank you, here is a gift for your next order.'+TAIL(a.e,link('g','C1')));
  const b=await p.evaluate(()=>vcCpnGet('C1'));assert.equal(b.code,a.c.code);assert.equal(b.expDate,a.c.expDate);});
run('A coupon sent before with the plain code can be resent as a scratch card, same code and date',{cpn:[cpn('C1','1797140074492000531',{sentAt:T0,expDate:'2099-01-21'})]},async p=>{
  await p.evaluate(()=>vcCpnSend('C1'));const m=text(await p.evaluate(()=>window._opened[0]));assert(m.includes(link('g','C1')));assert(!/VC-75|₹75/.test(m));const c=await p.evaluate(()=>vcCpnGet('C1'));assert.equal(c.code,'VC-75-ABCD');assert.equal(c.expDate,'2099-01-21');});
run('Special coupon message and Copy use the scratch link too',{cpn:[cpn('S1','',{special:true,code:'VC-S150-ABCD',amount:150,days:60})]},async p=>{
  await p.evaluate(()=>{window._cp='';Object.defineProperty(navigator,'clipboard',{value:{writeText:t=>{window._cp=t;return Promise.resolve()}},configurable:true});vcCpnCopyMsg('S1')});
  const r=await p.evaluate(()=>({t:window._cp,e:cpnDmy(vcCpnGet('S1').expDate),x:vcCpnGet('S1').expDate,w:cpnAddDays(today(),60)}));assert.equal(r.x,r.w);
  assert.equal(r.t,'Hi Asha Rani,\n\nYou are one of our special customers, and we are grateful for your support. Here is a special gift for your next order.'+TAIL(r.e,link('g','S1')));});
run('No link key yet: the coupon message is the old one with the code',{nokey:1,keyAnswer:{error:'x'},cpn:[cpn('C1','1797140074492000531')]},async p=>{
  await p.evaluate(()=>vcCpnSend('C1'));const m=text(await p.evaluate(()=>window._opened[0]));assert.match(m,/here is ₹75 off your next order\.\n\nCode: VC-75-ABCD\nValid till/);assert(!/https:|Scratch/.test(m));});
run('India Post import adds each new scan once; sync keeps them',{td:{CP111111111IN:{status:'In Transit',lastEvent:'Item Booked',lastEventTime:'2026-12-20T05:00:00.000Z',lastEventLocation:'Jalandhar',updatedAt:T0}}},async(p,be)=>{
  const imp=(ev,on,loc)=>p.evaluate(([ev,on,loc])=>_vcIpApplyRows([{'Article Number':'CP111111111IN','Status':'In Transit','Latest Event':ev,'Latest Event On':on,'Latest Location':loc,'Tariff':'₹105.25','Destination':'Ludhiana'}]),[ev,on,loc]);
  await imp('Dispatched','21/12/2026 09:00:00','Delhi NSH');await imp('Dispatched','21/12/2026 09:00:00','Delhi NSH');await imp('Arrived','22/12/2026 09:00:00','Ludhiana');
  const s=JSON.parse(await p.evaluate(()=>tdGet('CP111111111IN').scans));assert.deepEqual(s.map(x=>x[1]),['Item Booked','Dispatched','Arrived']);
  await p.waitForTimeout(3000);await p.evaluate(()=>syncAll(true));await waitIdle(p);assert.equal(JSON.parse(await p.evaluate(()=>tdGet('CP111111111IN').scans)).length,3);assert.equal(JSON.parse(be.sheets.Tracking.find(x=>x.id==='CP111111111IN').scans).length,3);});
run('Courier scans: full list oldest first, 20 at most, odd data ignored',{},async p=>{
  const r=await p.evaluate(()=>({a:_vcScansFrom([{eventTime:'2026-12-22 10:00:00',eventDetail:'Out for delivery',address:'Pune'},{eventTime:'2026-12-21 10:00:00',eventDetail:'Arrived'},{eventTime:'bad',eventDetail:'x'},null]),n:JSON.parse(_vcScansFrom(Array.from({length:50},(_,i)=>({eventTime:new Date(1.79e12+i*1e6).toISOString(),eventDetail:'e'+i})))).length,bad:['{oops','null','[1]','{"a":1}',5,null,undefined].map(_vcScansClean)}));
  assert.deepEqual(JSON.parse(r.a).map(x=>x[1]),['Arrived','Out for delivery']);assert.equal(r.n,20);assert(r.bad.every(x=>x===''));});
run('Odd ids and names cannot break the link or the pop-up',{td:DEL,cpn:[cpn('C1','1797140074492000531')],inv:[inv('1797140074492000531','CP111111111IN',{custName:'<img src=x onerror=window.pwn=1>'})]},async p=>{
  assert.deepEqual(await p.evaluate(()=>["a'b",'<x>','a b','x'.repeat(41),'',null,'../x'].map(i=>_vcLink('t',i))),['','','','','','','']);
  await p.waitForSelector('#review-popup.open',{timeout:9000});assert.equal(await p.evaluate(()=>window.pwn),undefined);});
(async()=>{let ok=0,bad=0;const only=process.argv[2];for(const t of tests){if(only&&!t.n.includes(only))continue;if(process.env.SHARD){const [i,n]=process.env.SHARD.split('/').map(Number);if(tests.indexOf(t)%n!==i)continue;}try{await t.f();ok++;console.log('PASS',t.n);}catch(e){bad++;console.log('FAIL',t.n,'\n   ',String(e.stack||e).slice(0,700));}}console.log(ok+' passed, '+bad+' failed');process.exit(bad?1:0);})();
