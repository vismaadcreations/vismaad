// v14.81.1: a delivered message sent in one year still counts as sent in the next (no 1-Jan re-prompt).
const {makeBackend,openApp,waitIdle}=require('./harness');
const assert=require('assert');
const TS='2026-06-01T00:00:00.000Z';
const INV={id:'D1',invNo:'INV/2026-27/040',invDate:'2026-11-22',custName:'Other Person',custPhone:'9000000001',tracking:'CP900000019IN',
  isGST:true,grandTotal:1000,shipping:0,custState:'Punjab',dispatchMethod:'post',invoiceStatus:'Active',itemsArr:[{desc:'Suit',qty:1,rate:1000}],invUpdatedAt:TS,updatedAt:TS,dispatchDate:'2026-11-20'};
const TRK={id:'CP900000019IN',status:'Delivered',deliveredOn:'2026-11-30',updatedAt:TS};
const SENT={id:'9000000001_delivery_review_CP900000019IN_2026',phone:'9000000001',type:'delivery_review_CP900000019IN',year:'2026',sentDate:'2026-11-30',name:'',updatedAt:'2026-11-30T10:00:00.000Z'};
const FEST={id:'9000000001_diwali_2026',phone:'9000000001',type:'diwali',year:'2026',sentDate:'2026-10-01',name:'',updatedAt:'2026-10-01T10:00:00.000Z'};
const tests=[];const T=(n,f)=>tests.push({n,f});
async function start(msgs,vp){
  const be=makeBackend();be.sheets.Invoices=[Object.assign({},INV)];be.sheets.Tracking=[Object.assign({},TRK)];be.sheets.MessageLog=msgs.map(m=>Object.assign({},m));
  const page=await openApp(be,{vc_inv:[INV],vc_tracking:{[TRK.id]:TRK}});
  if(vp)await page.setViewportSize(vp);
  await page.waitForTimeout(1500);await waitIdle(page,60000);
  await page.waitForFunction(()=>_sessionSheetRead===true,null,{timeout:30000});
  return page;
}
const in2027=fn=>`(()=>{const g=Date.prototype.getFullYear;Date.prototype.getFullYear=function(){return 2027;};try{return (${fn})();}finally{Date.prototype.getFullYear=g;}})()`;
T('Unit: delivered message sent in 2026 counts as sent when asked for 2027',async()=>{
  const page=await start([SENT]);
  try{assert.equal(await page.evaluate(()=>hasSentMsg('9000000001','delivery_review_CP900000019IN',2027)),true);}finally{await page.close2();}
});
T('Unit: festival messages still go by year (Diwali 2026 sent does not block Diwali 2027)',async()=>{
  const page=await start([FEST]);
  try{assert.deepEqual(await page.evaluate(()=>[hasSentMsg('9000000001','diwali',2026),hasSentMsg('9000000001','diwali',2027)]),[true,false]);}finally{await page.close2();}
});
T('On 1 January the Outreach list does not show last year\'s sent deliveries again',async()=>{
  const page=await start([SENT]);
  try{assert.equal(await page.evaluate(in2027(()=>getPendingDeliveryReviews('all',true).length)),0);}finally{await page.close2();}
});
T('On 1 January no popup for last year\'s sent deliveries',async()=>{
  const page=await start([SENT]);
  try{
    await page.evaluate(()=>lsSet('vc_review_popup_seen',[]));
    const q=await page.evaluate(in2027(()=>{checkReviewPopup();return _reviewPopupQueue.length;}));
    assert.equal(q,0);
  }finally{await page.close2();}
});
T('A delivery never sent still shows (in any year)',async()=>{
  const page=await start([]);
  try{assert.equal(await page.evaluate(in2027(()=>getPendingDeliveryReviews('all',true).length)),1);}finally{await page.close2();}
});
T('Security: odd values in the message log do not crash the check',async()=>{
  const page=await start([{id:'x',phone:'',type:'',year:''},{id:'y',phone:'<img>',type:null,year:null},SENT]);
  try{
    assert.equal(await page.evaluate(()=>hasSentMsg('9000000001','delivery_review_CP900000019IN',2030)),true);
    assert.equal(await page.evaluate(()=>hasSentMsg('','delivery_review_',2026)),false);
    assert.deepEqual(page.errors,[]);
  }finally{await page.close2();}
});
for(const [n,vp] of [['phone',{width:390,height:844}],['computer',{width:1366,height:768}]])
  T('Outreach page draws on the '+n+' screen in 2027 without errors',async()=>{
    const page=await start([SENT],vp);
    try{await page.evaluate(in2027(()=>{renderOutreachPage();return 1;}));await page.waitForTimeout(500);assert.deepEqual(page.errors,[]);}finally{await page.close2();}
  });
(async()=>{let pass=0,fail=0;for(const t of tests){try{await t.f();pass++;console.log('PASS',t.n);}catch(e){fail++;console.log('FAIL',t.n,'\n   ',e.message.split('\n')[0]);}}
  console.log(`\n${pass} passed, ${fail} failed`);process.exit(fail?1:0);})();
