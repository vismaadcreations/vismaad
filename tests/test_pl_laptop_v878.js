// v15.78.0: P&L in two columns on a laptop, with a month by month list. The phone page stays as it was. Made-up data only.
const {makeBackend,openApp,waitIdle}=require('./harness');const assert=require('assert');
const PH={width:390,height:844},LT={width:1366,height:650},SM={width:1280,height:620},TB={width:820,height:1100};
const T0='2026-01-01T00:00:00.000Z',J=x=>JSON.parse(JSON.stringify(x));
const ist=()=>new Date(Date.now()+330*6e4).toISOString().slice(0,10);
// first day of the month n months back
const M=n=>{const [y,m]=ist().split('-').map(Number),d=new Date(Date.UTC(y,m-1-n,1));return d.toISOString().slice(0,7)};
const NAME=n=>new Date(M(n)+'-15T00:00:00Z').toLocaleString('en-IN',{month:'long',timeZone:'UTC'});
let k=0;const bill=(n,o={})=>{k++;const suit=o.suit||1000+k*50;return{id:'I'+k,invNo:'T/'+k,invDate:M(n)+'-01',grandTotal:suit+80,suitsTotal:suit,shipping:80,shippingCost:90,discount:0,invoiceStatus:'Active',custName:'Buyer '+k,custPhone:'98765432'+(10+k%80),custState:'Punjab',channel:k%3?'WhatsApp':'Instagram',dispatchMethod:'walkin',tracking:'',costPrice:Math.round(suit*.7),itemsArr:[],updatedAt:T0,...o}};
const MANY=[];for(let n=0;n<9;n++)if(n!==3)for(let j=0;j<=n%3;j++)MANY.push(bill(n,{isGST:n<2}));
const tests=[];
async function start(vp,o){const be=makeBackend(),I=J(o.inv||MANY);be.sheets.Invoices=I;const p=await openApp(be,{vc_inv:I,vc_pur:J(o.pur||[]),vc_cn:J(o.cn||[]),vc_s:{address:'Addr',phone:'9999999999',bizName:'Test',gstStartDate:o.era?M(1)+'-01':''}});await p.setViewportSize(vp);await waitIdle(p,60000);
 await p.evaluate(([e])=>{checkReviewPopup=()=>{};checkFollowupPopup=()=>{};document.querySelectorAll('.modal-bg.open').forEach(x=>x.classList.remove('open'));if(e)S.gstStartDate=e;showSubPage('pl')},[o.era?M(1)+'-01':'']);await p.waitForSelector('#pl-sum');return p}
const T=(n,vp,f,o={})=>tests.push({n,f:async()=>{const p=await start(vp,o);try{await f(p);assert.deepEqual(p.errors,[])}finally{await p.close2()}}});
const per=async(p,k)=>{await p.evaluate(k=>setPLPeriod(k),k)};
const box=(p,s)=>p.locator(s).boundingBox();
const wide=p=>p.evaluate(()=>{const s=document.getElementById('sub-page-scroll');return s.scrollWidth>s.clientWidth+1||document.documentElement.scrollWidth>innerWidth+1});
const rows=p=>p.locator('#pl-months tr[data-m]').evaluateAll(a=>a.map(x=>({m:x.dataset.m,n:+x.dataset.n,s:+x.dataset.s,p:+x.dataset.p,vis:x.offsetParent!==null,txt:x.innerText.replace(/\s+/g,' ')})));
const net=p=>p.locator('#pl-sum [data-v]').last().getAttribute('data-v').then(Number);
const near=(a,b,m)=>assert.ok(Math.abs(a-b)<.06,(m||'')+' '+a+' vs '+b);

for(const [n,vp] of [['1366',LT],['1280',SM]])T('Laptop '+n+': two columns, no empty side, everything on the first screen',vp,async p=>{await per(p,'all');
 const a=await box(p,'#pl-sum'),b=await box(p,'#pl-months'),c=await box(p,'#pl-chan'),f=await box(p,'#pl-full'),s=await box(p,'#sub-page-scroll');
 assert.ok(b.x>=a.x+a.width,'months to the right');assert.ok(a.width<480,'amounts close to their names');assert.ok(s.x+s.width-(b.x+b.width)<40,'no empty side');assert.ok(c.y>=b.y+b.height);
 for(const [w,x] of [['sum',a],['months',b],['channels',c],['statement line',f]])assert.ok(x.y+x.height<=vp.height,w+' is on the first screen: '+(x.y+x.height));
 assert.equal(await p.locator('#pl-ch').isVisible(),false,'channels are not shown twice');assert.equal(await wide(p),false)},{era:1});
T('Laptop: the two rows of buttons share one line',LT,async p=>{const a=await box(p,'.pl-chips'),b=await box(p,'#pl-era-row');assert.ok(b.x>=a.x+a.width-1&&Math.abs(a.y-b.y)<8,JSON.stringify([a,b]))},{era:1});
for(const [n,vp] of [['phone',PH],['tablet',TB]])T('The '+n+' page is as before: one column, no month list, channels folded',vp,async p=>{await per(p,'all');assert.equal(await p.locator('#pl-months').isVisible(),false);assert.equal(await p.locator('#pl-chan').isVisible(),false);
 const a=await box(p,'#pl-sum'),f=await box(p,'#pl-full');assert.ok(f.y>=a.y+a.height);assert.ok(await p.locator('#pl-sum .card-title').isVisible());await p.locator('#pl-ch>summary').click();assert.match(await p.locator('#pl-ch').innerText(),/WhatsApp/);assert.equal(await wide(p),false)},{era:1});
T('All time: newest six months, the rest behind one line, together exactly the profit',LT,async p=>{await per(p,'all');let r=await rows(p);assert.equal(r.length,9,'a month without sales is there too');assert.equal(r[0].m,M(0));assert.deepEqual(r.map(x=>x.vis),r.map((x,i)=>i<6));assert.equal(r[3].n,0);
 near(r.reduce((a,x)=>a+x.p,0),await net(p),'profit');near(r.reduce((a,x)=>a+x.s,0),+(await p.locator('#pl-sum [data-v]').first().getAttribute('data-v')),'sales');
 assert.equal(await p.locator('#pl-mdiff').count(),0);const b=p.locator('#pl-earlier');assert.match(await b.innerText(),/3 earlier months/);await b.click();assert.ok((await rows(p)).every(x=>x.vis));await p.locator('#pl-earlier').click();assert.equal((await rows(p)).filter(x=>x.vis).length,6)});
T('Each month says the same as the page for that month',LT,async p=>{await per(p,'all');const r=await rows(p);await per(p,'thismonth');near(await net(p),r[0].p);await per(p,'lastmonth');near(await net(p),r[1].p)});
T('Year and quarter list their own months; one month is compared with the last six',LT,async p=>{for(const k of ['thisquarter','thisfy']){await per(p,k);const r=await rows(p);near(r.reduce((a,x)=>a+x.p,0),await net(p),k);const f=await p.evaluate(k=>getDateRange(k).from.slice(0,7),k);assert.equal(r[r.length-1].m,f<M(8)?M(8):f)}
 await per(p,'lastmonth');const r=await rows(p);assert.equal(r.length,6);assert.match(await p.locator('#pl-months .card-title').innerText(),/Last 6 months/);assert.equal(await p.locator('#pl-months tr.on').getAttribute('data-m'),M(1))});
T('Pre-GST and GST era: the months follow the choice',LT,async p=>{for(const e of ['pre','gst','all']){await p.evaluate(e=>{setPLEra(e);setPLPeriod('all')},e);near((await rows(p)).reduce((a,x)=>a+x.p,0),await net(p),e)}},{era:1});
T('Loss month in red with a minus; no sales at all is said, no broken words',LT,async p=>{await per(p,'all');const r=await rows(p);assert.ok(r[0].p<0);assert.match(r[0].txt,/− ₹/);assert.match(await p.locator('#pl-months tr[data-m] td:last-child').first().evaluate(e=>getComputedStyle(e).color),/179, 38, 30/);assert.doesNotMatch(await p.innerText('#pl-content'),/undefined|null|NaN|Infinity|Invalid/)},{inv:[bill(0,{costPrice:9000}),bill(1)]});
T('No bills yet',LT,async p=>{for(const k of ['all','thismonth','thisfy']){await per(p,k);assert.doesNotMatch(await p.innerText('#pl-content'),/undefined|NaN|Infinity|Invalid/)}assert.match(await p.innerText('#pl-content'),/No sales/)},{inv:[]});
T('A courier bill in Purchases for one month only: the difference is explained, not hidden',LT,async p=>{await per(p,'all');const r=await rows(p),n=await net(p),s=r.reduce((a,x)=>a+x.p,0);assert.ok(Math.abs(n-s)>1,'this data has a difference');assert.match(await p.locator('#pl-mdiff').innerText(),/months add up to ₹/)},{pur:[{id:'u1',date:M(0)+'-01',amount:118,gstRate:18,gstAmt:18,supplier:'India Post',updatedAt:T0}]});
T('Full statement: opens over the full width; the Pre-GST vs GST era table is there once',LT,async p=>{await per(p,'all');await p.locator('#pl-full>summary').click();assert.equal(await p.locator('#pl-full .card-title',{hasText:'Pre-GST vs GST era'}).count(),1);const f=await box(p,'#pl-full');assert.ok(f.width>950,''+f.width);
 const a=await box(p,'#pl-full .pl-st'),b=await box(p,'#pl-full .pl-gst');assert.ok(b.x>=a.x+a.width-1,'statement and GST side by side');assert.equal(await wide(p),false);await per(p,'thisfy');assert.ok(await p.locator('#pl-full').evaluate(e=>e.open),'stays open')},{era:1});
T('Phone: the era table is there once too',PH,async p=>{await per(p,'all');await p.locator('#pl-full>summary').click();assert.equal(await p.locator('#pl-full .card-title',{hasText:'Pre-GST vs GST era'}).count(),1)},{era:1});
T('A channel name with code in it is shown as text',LT,async p=>{await per(p,'all');assert.equal(await p.locator('#pl-chan img').count(),0);assert.match(await p.innerText('#pl-chan'),/<img/)},{inv:[bill(0,{channel:'<img src=x onerror=window.__x=1>'})]});

(async()=>{const only=process.env.ONLY;let bad=0;const q=tests.filter(t=>!only||t.n.includes(only));await Promise.all([0,1,2].map(async()=>{while(q.length){const t=q.shift();try{await t.f();console.log('PASS '+t.n)}catch(e){bad++;console.log('FAIL '+t.n+'\n  '+String(e.message).slice(0,400))}}}));process.exit(bad?1:0)})();
