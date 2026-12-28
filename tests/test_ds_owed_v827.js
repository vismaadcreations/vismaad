// v15.27.0 Dropship Report: Owed = what is still unpaid, shipping included, and adds up to Total due; Profit always counts shipping.
const {makeBackend,openApp,waitIdle}=require('./harness');const assert=require('assert');
const NOW=Date.now(),D=n=>new Date(NOW-n*864e5).toISOString().slice(0,10),T0=new Date(NOW-36e5).toISOString();
const ds=o=>Object.assign({prodNo:'',desc:'Suit',hsn:'540754',qty:1,unitPrice:1000,costPrice:600,discType:'rs',discVal:'',disc:0,dsSupId:'S1',dsSupName:'Amrit Textiles',dsDate:D(2),dsPaid:false,dsPaidDate:'',dsUpfront:false,dsShipPaid:false},o||{});
const inv=(id,items,o)=>Object.assign({id,invNo:'INV-'+id,invDate:D(2),grandTotal:1050,suitsTotal:1000,shipping:50,shippingCost:0,discount:0,invoiceStatus:'Active',custName:'Cust '+id,custState:'Punjab',
  dispatchMethod:'indiapost',tracking:'CP10000000'+(id.charCodeAt(0)%10)+'IN',itemsArr:items,updatedAt:T0,invUpdatedAt:T0},o||{});
const NP={tracking:''},CAN={invoiceStatus:'Cancelled'},RET={invoiceStatus:'Returned'},PAID={dsPaid:true,dsPaidDate:D(1)};
// A..: what is still to be paid differs on every bill
const INVS=()=>[
  inv('A',[ds()],{shippingCost:80}),                                              // nothing paid: 680
  inv('B',[ds(PAID)],{shippingCost:70}),                                          // suit paid: 70
  inv('C',[ds({dsShipPaid:true})],{shippingCost:60}),                             // shipping paid: 600
  inv('D',[ds({...PAID,dsShipPaid:true})],{shippingCost:55}),                     // all paid: 0
  inv('E',[ds({dsUpfront:true})],{shippingCost:45.5}),                            // upfront: 45.50
  inv('F',[ds({costPrice:0})],{shippingCost:40}),                                 // no cost price: shipping 40
  inv('G',[ds()]),                                                                // no shipping amount yet: 600
  inv('H',[ds({costPrice:0})]),                                                   // neither known: dash
  inv('I',[ds(),ds({qty:2,dsSupId:'S2',dsSupName:'Bela Fabrics'}),ds({dsSupId:'',dsSupName:''})],{shippingCost:100}), // split 25/50/25
  inv('J',[ds()],{...RET,shippingCost:33}),                                       // returned: 633
  inv('K',[ds({dsBackDate:D(1)})],{...RET,shippingCost:31}),                      // supplier took it back: shipping 31
  inv('L',[ds({...PAID,dsBackDate:D(1)})],{...RET,shippingCost:29}),              // refund due: shipping 29
  inv('M',[ds()],{...NP,...CAN}),                                                 // cancelled before posting: nothing
];
const tests=[];const T=(n,f)=>tests.push({n,f});
async function start(l,vp){
  l=l||INVS();const sup=[{id:'S1',name:'Amrit Textiles',updatedAt:T0},{id:'S2',name:'Bela Fabrics',updatedAt:T0}];
  const be=makeBackend();be.sheets.Invoices=JSON.parse(JSON.stringify(l));be.sheets.Suppliers=sup;
  const page=await openApp(be,{vc_inv:l,vc_sup:sup});if(vp)await page.setViewportSize(vp);
  await page.waitForTimeout(1500);await waitIdle(page,60000);await page.evaluate(()=>{showSubPage('dsreport');_dsOpen=new Set(['paid','dues','all','void','filt']);renderDSReport();});return{be,page};
}
const run=(n,f,l,vp)=>T(n,async()=>{const x=await start(l&&l(),vp);try{await f(x.page,x.be);assert.deepEqual(x.page.errors,[]);}finally{await x.page.close2();}});
// The table as the owner reads it: {bill: [cell of that column, ...]}
const col=(p,name)=>p.evaluate(name=>{
  const h=[...document.querySelectorAll('.ds-scroll thead th')].map(x=>x.innerText.trim()),i=h.indexOf(name),o={};if(i<0)throw new Error('no column '+name+' in '+h);
  document.querySelectorAll('.ds-scroll tbody tr').forEach(r=>{const k=r.cells[0].innerText.split('\n')[0].replace('INV-','');(o[k]=o[k]||[]).push(r.cells[i].innerText.trim());});return o;},name);
const num=s=>parseFloat(s.replace(/[^\d.-]/g,''));
const card=(p,s)=>p.locator('[data-ds-sup="'+s+'"]').innerText();
const totalDue=async(p,s)=>num((await card(p,s)).match(/Total due[^₹]*₹([\d,.]+)/)[1]);
const shown=(p,sel)=>p.evaluate(s=>{const e=document.querySelector(s);return e?e.innerText:'';},sel);
const owedAll=async p=>{const t=Object.values(await col(p,'Owed')).flat().reduce((s,x)=>s+(num(x)||0),0);
  const v=await p.$$eval('[data-ds-void-owed]',e=>e.map(x=>parseFloat(x.innerText.replace(/[^\d.]/g,''))));return t+v.reduce((s,x)=>s+x,0);};
const near=(a,b,m)=>assert.ok(Math.abs(a-b)<0.006,(m||'')+' '+a+' vs '+b);

run('The tick is gone and the heading is plain Owed',async p=>{
  const t=await p.locator('#ds-report-content').innerText();assert.doesNotMatch(t,/Include shipping|excl\. shipping|incl\. shipping/i);
  assert.equal(await p.evaluate(()=>typeof _dsShipToggle),'undefined');await col(p,'Owed');
});
run('Owed: suit and shipping still unpaid, bill by bill',async p=>{
  const o=await col(p,'Owed');
  const want={A:['₹680.00'],B:['₹70.00'],C:['₹600.00'],D:['₹0.00'],E:['₹45.50'],F:['₹40.00'],G:['₹600.00'],H:['—'],I:['₹625.00','₹1,250.00']};
  assert.deepEqual(o,want);
});
run('Owed in the table and in the cancelled list adds up to Total due on the cards',async p=>{
  assert.deepEqual(await p.$$eval('[data-ds-void-owed]',e=>Object.fromEntries(e.map(x=>[x.dataset.dsVoidOwed[0],x.innerText]))),{J:'₹633.00',K:'₹31.00',L:'₹29.00'});
  const a=await totalDue(p,'S1'),b=await totalDue(p,'S2');assert.equal(b,1250);near(a,680+70+600+45.5+40+600+625+633+31+29);near(await owedAll(p),a+b);
  near(num(await shown(p,'#ds-owed-total')),680+70+600+45.5+40+600+625+1250,'line under the table');near(num(await shown(p,'#ds-void-owed-total')),693,'line under the cancelled list');
  await p.selectOption('#ds-sup','S2');near(await owedAll(p),1250,'one supplier');assert.equal(num(await shown(p,'#ds-owed-total')),1250);
});
run('Marking suit or shipping paid lowers Owed and the card together',async p=>{
  const go=async(sel,want)=>{const b=await totalDue(p,'S1');await p.locator(sel).click();await p.waitForTimeout(200);assert.deepEqual((await col(p,'Owed')).A,[want]);near(await owedAll(p),await totalDue(p,'S1')+1250);return b-await totalDue(p,'S1');};
  near(await go('[data-ds-ship="A_0"]','₹600.00'),80);near(await go('[data-ds-suit="A_0"]','₹0.00'),600);
});
run('Splits in paise still add up',async p=>{near(await owedAll(p),await totalDue(p,'S1'));},
  ()=>[inv('A',[ds(),ds(),ds()],{shippingCost:100}),inv('B',[ds({costPrice:333.33,qty:3}),ds({dsPaid:true})],{shippingCost:77.77})]);
run('Profit counts shipping both ways, paid or not; a dash while something is missing',async p=>{
  const o=await col(p,'Profit');
  assert.equal(o.A[0],'₹370.00','1000 + 50 - 600 - 80');assert.equal(o.D[0],'₹395.00','paid makes no difference');assert.equal(o.E[0],'₹404.50','shipping gained is counted');
  assert.equal(o.F[0],'—');assert.equal(o.G[0],'—');assert.deepEqual(o.I,['₹387.50','₹775.00']);
});
run('Excel: one Owed and one Profit, the same as on the screen',async p=>{
  const c=await p.evaluate(async()=>{let b;window.vcSaveFile=x=>{b=x;};exportDSExcel();return(await b.text()).split('\n').map(l=>l.split(','));});
  assert.deepEqual(c[0].filter(h=>/Owed|Profit/.test(h)),['Owed','Profit']);const g=(id,h)=>c.find(x=>x[0]==='INV-'+id)[c[0].indexOf(h)];
  assert.deepEqual(['A','B','C','D','E','F','G','H','J','K','L'].map(k=>g(k,'Owed')),['680','70','600','0','45.5','40','600','','633','31','29']);
  assert.equal(g('M','Owed'),'0');assert.equal(g('A','Profit'),'370');assert.equal(g('G','Profit'),'');assert.equal(g('J','Profit'),'-33');
  near(c.slice(1).reduce((s,x)=>s+(+x[c[0].indexOf('Owed')]||0),0),await totalDue(p,'S1')+1250);
});
for(const [n,vp] of [['phone',{width:390,height:844}],['small phone',{width:320,height:640}],['computer',{width:1366,height:768}]])run('Layout on '+n,async p=>{
  assert.ok(await p.evaluate(()=>document.documentElement.scrollWidth-innerWidth)<=0);
  for(const s of ['#ds-owed-total','#ds-void-owed-total']){await p.locator(s).scrollIntoViewIfNeeded();const b=await p.locator(s).boundingBox();assert.ok(b.x>=0&&b.x+b.width<=vp.width+1,s);}
  if(process.env.SHOTS){await p.evaluate(()=>document.querySelector('.ds-scroll').scrollLeft=9999);await p.locator('#ds-owed-total').scrollIntoViewIfNeeded();await p.waitForTimeout(500);await p.screenshot({path:process.env.SHOTS+'/owed_'+n.replace(' ','_')+'.png'});}
},null,vp);
(async()=>{let p=0,f=0;const only=process.env.ONLY;for(const t of tests){if(only&&!t.n.includes(only))continue;try{await t.f();p++;console.log('PASS '+t.n);}catch(e){f++;console.log('FAIL '+t.n+'\n   '+String(e.message).slice(0,500));}}console.log(p+' passed, '+f+' failed');process.exit(f?1:0);})();
