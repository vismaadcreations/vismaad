// The age of stock counts calendar days in India, so it is the same at any hour. Made-up data only.
const {makeBackend,openApp,waitIdle}=require('./harness');
const assert=require('assert');
const DATES={today:'2026-12-29',yesterday:'2026-12-28',d45:'2026-11-14',d46:'2026-11-13',y1:'2025-12-29'};
(async()=>{let bad=0;const T=async(n,f)=>{try{await f();console.log('PASS',n);}catch(e){bad++;console.log('FAIL',n,'\n   ',e.message.slice(0,500));}};
  const stk=Object.entries(DATES).map(([k,d],i)=>({prodNo:String(i+1),name:'Suit '+k,qty:1,cost:500,sellPrice:900,dateAdded:d,variants:[],updatedAt:'2026-12-01T00:00:00Z'}));
  const be=makeBackend();be.sheets.Inventory=stk;const p=await openApp(be,{vc_stk:stk});await p.waitForTimeout(1200);await waitIdle(p,60000);
  const at=(t,f,a)=>p.evaluate(([t,src,a])=>{const R=Date,n=R.parse(t);window.Date=class extends R{constructor(...x){x.length?super(...x):super(n);}static now(){return n;}};try{return (0,eval)('('+src+')')(a);}finally{window.Date=R;}},[t,f.toString(),a]);
  for(const h of ['00:01','05:29','05:31','09:00','11:59','12:01','23:59'])await T('Ages at '+h+' in India',async()=>{
    assert.deepEqual(await at('2026-12-29T'+h+':00+05:30',d=>Object.values(d).map(getAgeDays),DATES),[0,1,45,46,365]);});
  await T('Home at 9 am: the suit of 46 days is in the list, the one of 45 is not',async()=>{
    const t=await at('2026-12-29T09:00:00+05:30',()=>{renderDashboard();return document.getElementById('dash-aging').textContent;});
    assert.match(t,/Suit d46/);assert.match(t,/46 days in stock/);assert.doesNotMatch(t,/Suit d45/);assert.ok(t.indexOf('Suit y1')<t.indexOf('Suit d46'));});
  await T('A date in the future is 0, never minus; missing or odd dates do not crash or join the old list',async()=>{
    const r=await p.evaluate(()=>[getAgeDays('2099-01-01'),...['',null,undefined,'soon','<b>'].map(d=>getAgeDays(d)>45)]);assert.deepEqual(r,[0,false,false,false,false,false]);});
  await T('No errors on the page',async()=>assert.deepEqual(p.errors,[]));
  await p.close2();console.log(bad?bad+' FAILED':'ALL PASSED');process.exit(bad?1:0);})();
