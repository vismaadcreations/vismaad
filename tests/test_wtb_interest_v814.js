// v15.14.0: "What to buy" report (More > Reports) and interest in each suit (Catalogue visits, Code.gs v17 catSuits).
const {makeBackend,openApp,waitIdle}=require('./harness');const assert=require('assert');
const PH={width:390,height:844},SM={width:360,height:600},LP={width:1366,height:720};
const DAY=864e5,iso=ms=>new Date(ms+330*60000).toISOString().slice(0,10),ago=d=>iso(Date.now()-d*DAY);
const tests=[];const T=(n,f)=>tests.push({n,f});
// products: prodNo, fabric, sellPrice, cost, qty left, qtyOriginal, received days ago, supplier
const P=(no,fabric,sell,cost,left,orig,days,sup)=>({prodNo:no,name:'Suit '+no,fabric,sellPrice:sell,cost,qty:left,qtyOriginal:orig,dateAdded:ago(days),billSupplier:sup||'',variants:[],updatedAt:'2026-12-01T00:00:00Z'});
const I=(id,days,items,o={})=>Object.assign({id,invNo:id,invDate:ago(days),custName:'C',phone:'9876543210',itemsArr:items,grandTotal:items.reduce((s,i)=>s+i.qty*i.unitPrice,0)+(o.shipping||0),shipping:o.shipping||0,status:'Paid',updatedAt:'2026-12-01T00:00:00Z'},o);
const L=(prodNo,qty,unitPrice,costPrice)=>({prodNo,name:'Suit '+prodNo,qty,unitPrice,costPrice:costPrice||0});
// Organza sells fast: 5 bought, 4 sold within ~10 days. Khadi sits: 6 bought, 1 sold, 5 left for 80 days.
const STK=[P(101,'Organza',1850,1200,1,5,60,'Jaipur Prints'),P(102,'khadi ',1450,900,5,6,80,'Ludhiana Mills'),P(103,'',2450,0,2,2,40,''),P(104,'Organza',950,600,0,3,20,'Jaipur Prints')];
const INV=[I('B1',50,[L(101,2,1850,1200)]),I('B2',52,[L(101,2,1850)]),I('B3',35,[L(102,1,1450,900)]),I('B4',15,[L(104,3,950,600)]),I('BX',10,[L(101,1,1850)],{invoiceStatus:'Cancelled'}),I('DS',9,[Object.assign(L(102,1,1450),{dsSupId:'s1'})])];
async function start(vp=PH,o={}){const be=makeBackend();const stk=o.stk||STK,inv=o.inv||INV;be.sheets.Inventory=stk.map(p=>Object.assign({},p,{variants:'[]'}));be.sheets.Invoices=inv.filter(Boolean).map(x=>Object.assign({},x,{itemsArr:JSON.stringify(x.itemsArr)}));
  be.suits=o.suits||{ok:true,suits:{},days:62};be.counts={ok:true,days:{}};be.calls=[];const base=be.handleGet;
  be.handleGet=url=>{const q=Object.fromEntries(new URL(url).searchParams),a=x=>({status:200,body:q.callback+'('+JSON.stringify(x)+')'});
    if(q.action==='catSuits'){be.calls.push(q);if(o.hang)return null;return a(q.t==='tok123'?be.suits:{authRequired:true})}
    if(q.action==='catCounts')return a(be.counts);return base(url)};
  const page=await openApp(be,Object.assign({vc_inv:inv,vc_stk:stk},o.seed||{}));page.be=be;await page.setViewportSize(vp);await page.waitForTimeout(1200);await waitIdle(page,60000);return page}
const sub=async(p,id)=>{await p.evaluate(id=>showSubPage(id),id);await p.waitForTimeout(300)};
const fits=p=>p.evaluate(()=>{const c=document.getElementById('sub-page-content')||document.body;return[...c.querySelectorAll('*')].every(e=>{const r=e.getBoundingClientRect();return r.right<=innerWidth+1})});
const with_=(n,vp,o,f)=>T(n,async()=>{const p=await start(vp,o);try{await f(p);assert.deepEqual(p.errors,[])}finally{await p.close2()}});
const data=(p,o)=>p.evaluate(o=>vcWtbData(vcViewInvs(),inventory,o),o||{months:'all'});

// ── unit: the numbers ──
with_('counts bought, sold, left per fabric; cancelled bills and dropship lines are not sales',PH,{},async p=>{const d=await data(p);const f=Object.fromEntries(d.groups.fabric.map(g=>[g.label,g]));
  assert.deepEqual(Object.keys(f).sort(),['Fabric not set','Khadi','Organza']);assert.equal(f.Organza.bought,8);assert.equal(f.Organza.sold,7);assert.equal(f.Organza.left,1);assert.equal(f.Khadi.sold,1);assert.equal(f.Khadi.left,5);assert.equal(f.Khadi.bought,6)});
with_('average days to sell, profit a piece, money tied up; 20% estimate when no cost, marked est.',PH,{},async p=>{const d=await data(p);const f=Object.fromEntries(d.groups.fabric.map(g=>[g.label,g]));
  // Organza: 101 x4 sold ~9 days after arrival (60-50/52), 104 x3 sold 5 days after arrival -> (2*10+2*8+3*5)/7
  assert.ok(Math.abs(f.Organza.avgDays-(2*10+2*8+3*5)/7)<0.6,f.Organza.avgDays);
  // profit: 101 lines (1850-1200)*4, 104 (950-600)*3 -> 3650/7
  assert.ok(Math.abs(f.Organza.profitPer-(650*4+350*3)/7)<1,f.Organza.profitPer);assert.equal(f.Organza.profitEst,false);
  assert.equal(f.Khadi.tied,5*900);assert.equal(f.Khadi.tiedEst,false);
  const n=f['Fabric not set'];assert.equal(n.tiedEst,true);assert.ok(Math.abs(n.tied-2*2450/1.2)<1,n.tied)});
with_('price bands and suppliers',PH,{},async p=>{const d=await data(p);const b=Object.fromEntries(d.groups.band.map(g=>[g.label,g]));
  assert.ok(b['Under ₹1,000']&&b['₹1,000–1,499']&&b['₹1,500–1,999']&&b['₹2,000 and up'],Object.keys(b));assert.equal(b['Under ₹1,000'].sold,3);
  const s=Object.fromEntries(d.groups.supplier.map(g=>[g.label,g]));assert.equal(s['Jaipur Prints'].sold,7);assert.ok(s['Supplier not recorded'])});
with_('Buy more and Go slow picks; "not set" groups are never picked',PH,{},async p=>{const d=await data(p);
  assert.deepEqual(d.picks.fabric.more.map(g=>g.label),['Organza']);assert.deepEqual(d.picks.fabric.slow.map(g=>g.label),['Khadi']);
  assert.ok(!JSON.stringify(d.picks).includes('not set')&&!JSON.stringify(d.picks).includes('not recorded'))});
with_('date range: only stock received in the range',PH,{},async p=>{const d=await data(p,{months:'1'});const f=Object.fromEntries(d.groups.fabric.map(g=>[g.label,g]));
  assert.deepEqual(Object.keys(f),['Organza']);assert.equal(f.Organza.bought,3)});
with_('GST bills: price and cost without GST; bill shipping is not counted as suit money',PH,{inv:[I('G1',10,[L(104,3,1050,630)],{isGST:true,shipping:100})]},async p=>{const d=await data(p);const g=d.groups.fabric.find(x=>x.label==='Organza');
  assert.ok(Math.abs(g.profitPer-(1050-630)/1.05)<1,g.profitPer)});
with_('a bill discount lowers the profit',PH,{inv:[I('D1',10,[L(104,3,950,600)],{grandTotal:3*950-300})]},async p=>{const d=await data(p);const g=d.groups.fabric.find(x=>x.label==='Organza');assert.ok(Math.abs(g.profitPer-250)<1,g.profitPer)});
with_('damaged data: no crash, no NaN',PH,{stk:[Object.assign(P(1,null,'abc',-5,'x',undefined,1),{dateAdded:'not a date'}),{prodNo:2},P(3,'Silk',1500,800,1,1,5)],inv:[{id:'Z',invDate:'oops',itemsArr:null},{id:'Y',invDate:ago(1),itemsArr:[null,{prodNo:3,qty:'two',unitPrice:'x'},{prodNo:999,qty:1,unitPrice:100}]},null]},async p=>{
  const d=await data(p);assert.ok(!/NaN|Infinity/.test(JSON.stringify(d.groups)),JSON.stringify(d.groups));await sub(p,'whattobuy');assert.doesNotMatch(await p.innerText('#vc-wtb'),/NaN|undefined/)});

// ── integration: the screen ──
with_('Reports has a What to buy row; the page shows picks and the fabric list',PH,{},async p=>{await p.evaluate(()=>showPage('more',document.getElementById('bnav-more')));await p.waitForTimeout(300);
  const row=p.locator('button.ui-row:has-text("What to buy")');assert.equal(await row.count(),1);await row.click();await p.waitForSelector('#vc-wtb');const t=await p.innerText('#vc-wtb');
  assert.match(t,/Buy more/);assert.match(t,/Go slow/);assert.match(t,/Organza/);assert.match(t,/Khadi/);assert.match(t,/₹4,500/);assert.match(t,/est\./)});
with_('switching to price band and supplier, and the range, redraws',PH,{},async p=>{await sub(p,'whattobuy');await p.click('#vc-wtb [data-wtb-by="supplier"]');assert.match(await p.innerText('#vc-wtb'),/Jaipur Prints/);
  await p.click('#vc-wtb [data-wtb-by="band"]');assert.match(await p.innerText('#vc-wtb'),/₹2,000 and up/);await p.selectOption('#vc-wtb-range','1');assert.doesNotMatch(await p.innerText('#vc-wtb'),/₹2,000 and up/)});
with_('follows the GST-era view',PH,{seed:{vc_gst_view:true,vc_s:{address:'A',phone:'9999999999',bizName:'T',gstStartDate:ago(25)}}},async p=>{const d=await data(p);const f=Object.fromEntries(d.groups.fabric.map(g=>[g.label,g]));
  assert.deepEqual(Object.keys(f),['Organza']);assert.equal(f.Organza.sold,3);await sub(p,'whattobuy');assert.match(await p.innerText('#vc-wtb'),/GST/)});
with_('names from the sheet are shown as text, never run',PH,{stk:[P(1,'<img src=x onerror="window.__x=1">',1500,800,2,4,20,'<b>Evil</b>')],inv:[I('E',10,[L(1,2,1500,800)])]},async p=>{await sub(p,'whattobuy');
  await p.click('#vc-wtb [data-wtb-by="supplier"]');assert.match(await p.innerText('#vc-wtb'),/<b>Evil<\/b>/);assert.equal(await p.evaluate(()=>window.__x),undefined);assert.equal(await p.locator('#vc-wtb img').count(),0)});
with_('no stock yet: a plain message',PH,{stk:[],inv:[]},async p=>{await sub(p,'whattobuy');assert.match(await p.innerText('#vc-wtb'),/No stock/)});
for(const [nm,vp] of [['small phone',SM],['laptop',LP]])with_('What to buy fits a '+nm,vp,{},async p=>{await sub(p,'whattobuy');assert.ok(await fits(p))});

// ── interest in each suit ──
const SU={ok:true,days:62,suits:{102:[40,3],101:[12,4],103:[2,0],999:[9,1]}};
with_('Catalogue visits lists each suit: views, Buy Now taps, left or sold, days in stock',PH,{suits:SU},async p=>{await sub(p,'catvisits');await p.waitForFunction(()=>/Interest in each suit/.test((document.getElementById('vc-cv')||{}).innerText||''));
  const t=await p.innerText('#vc-cv');assert.match(t,/#102/);assert.match(t,/Suit 102/);assert.match(t,/40/);assert.match(t,/5 left/);assert.match(t,/(79|80) days in stock/);assert.match(t,/#999/);assert.match(t,/Not in stock list/)});
with_('looked at a lot, in stock 30+ days and no sale in 30 days is flagged and listed first; new suits and suits not in stock are not',PH,{suits:SU,stk:STK.concat([P(105,'Silk',1500,800,1,1,10)]),inv:INV},async p=>{p.be.suits.suits[105]=[50,2];await sub(p,'catvisits');await p.waitForFunction(()=>/Interest in each suit/.test(document.getElementById('vc-cv').innerText));
  const flagged=await p.$$eval('#vc-cv [data-cs-flag]',a=>a.map(x=>x.getAttribute('data-cs-flag')));assert.deepEqual(flagged,['102','101']);
  const order=await p.$$eval('#vc-cv [data-cs-row]',a=>a.map(x=>x.getAttribute('data-cs-row')));assert.equal(order[0],'102')});
with_('per-suit read is signed-in only and its failure does not hide the daily counts',PH,{suits:{error:'boom'}},async p=>{await sub(p,'catvisits');await p.waitForFunction(()=>/Catalogue visits/.test(document.getElementById('vc-cv').innerText)&&!/Loading/.test(document.getElementById('vc-cv').innerText));
  assert.ok(p.be.calls.every(c=>c.t==='tok123'));assert.match(await p.innerText('#vc-cv'),/Could not load the interest in each suit/)});
with_('hostile answer from the server is cleaned',PH,{suits:{ok:true,suits:{'<img src=x onerror=window.__y=1>':[1,1],'__proto__':[5,5],12:['x',-4],13:'bad',14:[1e12,2]}}},async p=>{await sub(p,'catvisits');await p.waitForFunction(()=>/Interest in each suit/.test(document.getElementById('vc-cv').innerText));
  const t=await p.innerText('#vc-cv');assert.doesNotMatch(t,/NaN|onerror|proto/);assert.equal(await p.evaluate(()=>window.__y),undefined)});
with_('no counts yet: a plain message',PH,{suits:{ok:true,suits:{}}},async p=>{await sub(p,'catvisits');await p.waitForFunction(()=>/No suit has been looked at/.test(document.getElementById('vc-cv').innerText))});
for(const [nm,vp] of [['small phone',SM],['laptop',LP]])with_('suit interest fits a '+nm,vp,{suits:SU},async p=>{await sub(p,'catvisits');await p.waitForFunction(()=>/Interest in each suit/.test(document.getElementById('vc-cv').innerText));assert.ok(await fits(p))});

(async()=>{const only=process.env.ONLY;let pass=0,fail=0;for(const t of tests){if(only&&!t.n.includes(only))continue;try{await t.f();pass++;console.log('PASS',t.n)}catch(e){fail++;console.log('FAIL',t.n,'\n   ',String(e.message).split('\n').slice(0,4).join('\n    '))}}
  console.log(`\n${pass} passed, ${fail} failed`);process.exit(fail?1:0)})();
