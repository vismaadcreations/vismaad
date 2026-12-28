// v15.33.0 Dropship Report: Select all, then mark suits paid, or suits and shipping, on a chosen date after one question.
const {makeBackend,openApp,waitIdle}=require('./harness');const assert=require('assert');
const NOW=Date.now(),D=n=>new Date(NOW-n*864e5).toISOString().slice(0,10),T0=new Date(NOW-36e5).toISOString();
const ds=o=>Object.assign({prodNo:'',desc:'Suit',hsn:'540754',qty:1,unitPrice:1000,costPrice:600,discType:'rs',discVal:'',disc:0,dsSupId:'S1',dsSupName:'Amrit Textiles',dsDate:D(2),dsPaid:false,dsPaidDate:'',dsUpfront:false,dsShipPaid:false},o||{});
const inv=(id,items,o)=>Object.assign({id,invNo:'INV-'+id,invDate:D(2),grandTotal:1050,suitsTotal:1000,shipping:50,shippingCost:0,discount:0,invoiceStatus:'Active',custName:'Cust '+id,custState:'Punjab',
  dispatchMethod:'indiapost',tracking:'CP10000000'+(id.charCodeAt(0)%10)+'IN',itemsArr:items,updatedAt:T0,invUpdatedAt:T0},o||{});
const NP={tracking:''},CAN={invoiceStatus:'Cancelled'},RET={invoiceStatus:'Returned'},PAID={dsPaid:true,dsPaidDate:D(1)};
const OLD={dsPaid:true,dsPaidDate:'2026-07-16'};
const INVS=()=>[
  inv('A',[ds()],{shippingCost:80}),                                             // both due
  inv('B',[ds({qty:2}),ds({dsSupId:'S2',dsSupName:'Bela Fabrics'}),ds({dsSupId:'',dsSupName:''})],{shippingCost:100}), // two suppliers and an own suit
  inv('C',[ds({...OLD,dsShipPaid:true,dsShipPaidDate:'2026-07-17'})],{shippingCost:55}), // all paid long ago
  inv('D',[ds({dsUpfront:true})],{shippingCost:40}),                             // upfront, shipping due
  inv('E',[ds({costPrice:0,qty:2})],{shippingCost:30}),                          // no cost price
  inv('F',[ds()]),                                                               // shipping amount not known
  inv('G',[ds()],{...RET,shippingCost:70}),                                      // returned, still due
  inv('H',[ds({dsBackDate:D(1)})],{...RET,shippingCost:60}),                     // supplier took it back
  inv('I',[ds()],{...NP,...CAN}),                                                // never posted
  inv('J',[ds({costPrice:500})],{shippingCost:20,invDate:D(30)}),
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

const prof=p=>p.evaluate(()=>Object.fromEntries([...document.querySelectorAll('[data-ds-profit]')].map(e=>[e.dataset.dsProfit,e.innerText.trim()])));
const money=n=>(n<0?'-':'')+'₹'+Math.abs(n).toLocaleString('en-IN',{minimumFractionDigits:2});
const amt=s=>num(s.replace(/\u2212/g,'-'));
const color=(p,sel)=>p.evaluate(s=>getComputedStyle(document.querySelector(s+' strong')).color,sel);
const GREEN='rgb(30, 126, 69)',RED='rgb(192, 57, 43)';
const S='[data-ds-profit="S1"]',U='#ds-profit-total';

const ticked=p=>p.evaluate(()=>[..._dsSelected].sort().join(' '));
const all=async p=>{if(!await p.evaluate(()=>_dsSelectMode))await p.click('#ds-bulk');await p.click('#ds-all');};
const ok=p=>p.click('#confirm-modal-ok');
const one=(p,id,i)=>p.evaluate(([id,i])=>expandItems(invoices.find(x=>x.id===id).itemsArr)[i||0],[id,i]);
const snap=p=>p.evaluate(()=>JSON.stringify(invoices));
const ask=p=>p.locator('#confirm-modal').innerText();

run('Select all ticks what is still unpaid and nothing else; again clears',async p=>{
  assert.equal(await p.locator('#ds-all').count(),0,'only after Bulk mark');await all(p);
  assert.equal(await ticked(p),'A_0 B_0 B_1 F_0 G_0 J_0');assert.equal(await p.locator('.ds-scroll input:checked').count(),5);assert.equal(await p.locator('[data-ds-void] input:checked').count(),1);
  assert.match(await p.locator('#ds-pay-bar').innerText(),/2 suits with no cost price/);
  await p.click('#ds-all');assert.equal(await ticked(p),'');assert.equal(await p.locator('#ds-mark-suits').count(),0);
});
run('Buttons show the suits and the amount',async p=>{
  await all(p);assert.match(await p.locator('#ds-mark-suits').innerText(),/Mark 7 suits paid · ₹4,100\.00/);
  assert.match(await p.locator('#ds-mark-both').innerText(),/suits \+ shipping paid · ₹4,345\.00/,'80+50+25+70+20');
});
run('Suits paid: asks first, then marks only the suits, on the chosen date',async(p,be)=>{
  await all(p);const b=await snap(p);await p.fill('#ds-paid-on','2026-12-20');await p.dispatchEvent('#ds-paid-on','change');assert.equal(await ticked(p),'A_0 B_0 B_1 F_0 G_0 J_0');
  await p.click('#ds-mark-suits');assert.match(await ask(p),/Mark 7 suits paid, ₹4,100\.00\?/);assert.match(await ask(p),/20-12-2026/);assert.equal(await snap(p),b,'nothing before the answer');await ok(p);
  for(const [k,i] of [['A',0],['B',0],['B',1],['F',0],['G',0],['J',0]]){const x=await one(p,k,i);assert.equal(x.dsPaid,true,k);assert.equal(x.dsPaidDate,'2026-12-20');assert.ok(!x.dsShipPaid,k);}
  const o=await one(p,'B',2);assert.ok(!o.dsPaid,'own suit');assert.equal((await one(p,'C')).dsPaidDate,'2026-07-16');const d=await one(p,'D');assert.ok(d.dsUpfront&&!d.dsPaid);assert.ok(!(await one(p,'E')).dsPaid);
  assert.equal(await p.evaluate(()=>Object.values(_dsTotals(_dsRows())).reduce((s,x)=>s+x.suitDue,0)),0);assert.equal(await p.evaluate(()=>_dsSelectMode),false);
  await p.waitForTimeout(1500);const row=be.sheets.Invoices.find(x=>x.id==='A');assert.match(typeof row.itemsArr==='string'?row.itemsArr:JSON.stringify(row.itemsArr),/"dsPaidDate":"2026-12-20"/,'saved in the sheet');
});
run('Suits + shipping: both paid; shipping without an amount stays open and is said',async p=>{
  await all(p);await p.click('#ds-mark-both');assert.match(await ask(p),/Mark 7 suits and their shipping paid, ₹4,345\.00\?/);assert.match(await ask(p),/1 suit has no shipping amount yet/);await ok(p);
  const t=await p.evaluate(()=>today());for(const k of ['A','G','J']){const x=await one(p,k);assert.ok(x.dsPaid&&x.dsShipPaid,k);assert.equal(x.dsShipPaidDate,t);}
  const f=await one(p,'F');assert.ok(f.dsPaid&&!f.dsShipPaid);assert.ok(!(await one(p,'B',2)).dsShipPaid);assert.equal((await one(p,'C')).dsShipPaidDate,'2026-07-17');assert.ok(!(await one(p,'D')).dsShipPaid,'not ticked');
});
run('Saying no changes nothing and keeps the ticks',async p=>{
  await all(p);const b=await snap(p);await p.click('#ds-mark-both');await p.evaluate(()=>closeConfirmModal());assert.equal(await snap(p),b);assert.equal(await ticked(p),'A_0 B_0 B_1 F_0 G_0 J_0');
});
run('Follows supplier and date filters, and a changed filter clears the ticks',async p=>{
  await p.selectOption('#ds-sup','S2');await all(p);assert.equal(await ticked(p),'B_1');await p.selectOption('#ds-sup','all');assert.equal(await ticked(p),'');
  await p.evaluate(d=>{_dsDateFrom=d;_dsFilter();},D(5));await p.click('#ds-all');assert.equal(await ticked(p),'A_0 B_0 B_1 F_0 G_0 J_0'.replace(' J_0',''));
},()=>INVS().map(x=>x.id==='J'?{...x,itemsArr:[{...x.itemsArr[0],dsDate:D(30)}]}:x));
run('In Missing details, only the suits listed there',async p=>{await p.evaluate(()=>{_dsMissToggle();});await all(p);assert.equal(await ticked(p),'F_0');});
run('Ticks by hand: settled and no-cost suits cannot be ticked; upfront suit can have its shipping paid',async p=>{
  await p.click('#ds-bulk');const box=k=>p.locator('[data-ds-tick="'+k+'"]');assert.ok(await box('C_0').isDisabled());assert.ok(await box('E_0').isDisabled());
  await box('D_0').check();assert.equal(await p.locator('#ds-mark-suits').count(),0);assert.match(await p.locator('#ds-mark-both').innerText(),/₹40\.00/);await p.click('#ds-mark-both');await ok(p);
  const d=await one(p,'D');assert.ok(d.dsShipPaid&&d.dsUpfront&&!d.dsPaid);
});
run('A suit paid meanwhile, on another device, keeps its date',async p=>{
  await all(p);await p.click('#ds-mark-suits');await p.evaluate(()=>{const x=invoices.find(i=>i.id==='A'),a=expandItems(x.itemsArr);a[0].dsPaid=true;a[0].dsPaidDate='2026-12-01';x.itemsArr=a;});await ok(p);assert.equal((await one(p,'A')).dsPaidDate,'2026-12-01');
});
run('A blank or odd date becomes today',async p=>{
  await all(p);await p.evaluate(()=>{_dsPayDate='"><img src=x onerror="window.__x=1">';renderDSReport();});await p.click('#ds-mark-suits');assert.equal(await p.locator('#confirm-modal img').count(),0);await ok(p);assert.equal((await one(p,'A')).dsPaidDate,await p.evaluate(()=>today()));assert.equal(await p.evaluate(()=>window.__x),undefined);
});
run('Nothing unpaid: the button is off and says so',async p=>{await p.click('#ds-bulk');assert.ok(await p.locator('#ds-all').isDisabled());assert.match(await p.locator('#ds-pay-bar').innerText(),/No unpaid suits/);},()=>[INVS()[2]]);
run('Security: hostile ids and names run nothing and can still be marked',async p=>{
  await all(p);await p.click('#ds-mark-suits');await ok(p);assert.equal(await p.evaluate(()=>window.__x),undefined);assert.ok(await p.evaluate(()=>invoices.every(i=>expandItems(i.itemsArr)[0].dsPaid)));
},()=>{const X='"><img src=x onerror="window.__x=1">';return[inv("');window.__x=2;//\\",[ds({desc:X,dsSupName:X})],{custName:X,invNo:X}),inv("a_b'c",[ds()],{shippingCost:5})];});
for(const [n,vp] of [['phone',{width:390,height:844}],['small phone',{width:320,height:640}],['computer',{width:1366,height:768}]])run('Layout on '+n,async p=>{
  await all(p);assert.ok(await p.evaluate(()=>document.documentElement.scrollWidth-innerWidth)<=0);
  for(const s of ['#ds-all','#ds-mark-suits','#ds-mark-both','#ds-paid-on']){const b=await p.locator(s).boundingBox();assert.ok(b.x>=0&&b.x+b.width<=vp.width+1&&b.height>=(vp.width>1000?28:32),s+JSON.stringify(b));}
  if(process.env.SHOTS){await p.waitForTimeout(500);await p.screenshot({path:process.env.SHOTS+'/all_'+n.replace(' ','_')+'.png'});await p.click('#ds-mark-both');await p.waitForTimeout(500);await p.screenshot({path:process.env.SHOTS+'/ask_'+n.replace(' ','_')+'.png'});}
},null,vp);
(async()=>{let p=0,f=0;const only=process.env.ONLY;for(const t of tests){if(only&&!t.n.includes(only))continue;try{await t.f();p++;console.log('PASS '+t.n);}catch(e){f++;console.log('FAIL '+t.n+'\n   '+String(e.message).slice(0,500));}}console.log(p+' passed, '+f+' failed');process.exit(f?1:0);})();
