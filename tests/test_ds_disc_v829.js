// v15.29.0 Dropship Report: discounts (suit, bill, coupon, UPI adjustment) come off Sale and Profit.
const {makeBackend,openApp,waitIdle}=require('./harness');const assert=require('assert');
const NOW=Date.now(),D=n=>new Date(NOW-n*864e5).toISOString().slice(0,10),T0=new Date(NOW-36e5).toISOString();
const ds=o=>Object.assign({prodNo:'',desc:'Suit',hsn:'540754',qty:1,unitPrice:1000,costPrice:600,discType:'rs',discVal:'',disc:0,dsSupId:'S1',dsSupName:'Amrit Textiles',dsDate:D(2),dsPaid:false,dsPaidDate:'',dsUpfront:false,dsShipPaid:false},o||{});
const inv=(id,items,o)=>Object.assign({id,invNo:'INV-'+id,invDate:D(2),grandTotal:1050,suitsTotal:1000,shipping:50,shippingCost:0,discount:0,invoiceStatus:'Active',custName:'Cust '+id,custState:'Punjab',
  dispatchMethod:'indiapost',tracking:'CP10000000'+(id.charCodeAt(0)%10)+'IN',itemsArr:items,updatedAt:T0,invUpdatedAt:T0},o||{});
const NP={tracking:''},CAN={invoiceStatus:'Cancelled'},RET={invoiceStatus:'Returned'},PAID={dsPaid:true,dsPaidDate:D(1)};
const OWN={dsSupId:'',dsSupName:''};
const INVS=()=>[
  inv('A',[ds({unitPrice:1200,costPrice:800})],{shipping:0,shippingCost:50,discount:45}),               // 1155 sale, 305 profit
  inv('B',[ds({unitPrice:3000}),ds({...OWN,unitPrice:1000})],{shipping:0,shippingCost:100,discount:400}), // by price: 300 of 400
  inv('C',[ds({discVal:'100',disc:100}),ds({...OWN})],{shipping:0,shippingCost:100,discount:100}),      // the suit's own discount: all 100
  inv('D',[ds({...OWN,discVal:'100',disc:100}),ds()],{shipping:0,shippingCost:100,discount:100}),       // own suit's discount: none here
  inv('E',[ds({discType:'pct',discVal:'10',disc:100}),ds({...OWN,unitPrice:900})],{shipping:0,shippingCost:100,discount:190}), // 100 + half of 90
  inv('F',[ds()],{shipping:0,shippingCost:50,discount:150.4,cpnId:'c1',cpnCode:'VC-TEST',cpnAmt:150,qrAdj:0.4}), // coupon and UPI paise are inside discount
  inv('G',[ds({discVal:'500',disc:500}),ds({...OWN})],{shipping:0,shippingCost:100,discount:100}),      // bill edited to less than the suit discount: share by price
  inv('H',[ds({qty:2})],{shipping:0,shippingCost:100,discount:0}),                                       // no discount
  inv('I',[ds()],{...RET,shippingCost:70,discount:200}),                                                 // returned: only courier money
  inv('J',[ds({unitPrice:500})],{shipping:0,shippingCost:50,discount:9999}),                             // more than the bill: sale 0
];
const SALE={A:[1155],B:[2700],C:[900],D:[1000],E:[855],F:[849.6],G:[950],H:[2000],J:[0]};
const PROF={A:[305],B:[2050],C:[250],D:[350],E:[205],F:[199.6],G:[300],H:[700],J:[-650]};
const sum=o=>Object.values(o).flat().reduce((s,x)=>s+x,0);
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

const nums=async(p,name)=>Object.fromEntries(Object.entries(await col(p,name)).map(([k,v])=>[k,v.map(num)]));
run('Sale and Profit of each suit are after its share of the discount',async p=>{assert.deepEqual(await nums(p,'Sale'),SALE);assert.deepEqual(await nums(p,'Profit'),PROF);});
run('Totals on the card and under the table follow',async p=>{
  near(num((await card(p,'S1')).match(/Total Sale: ₹([\d,.]+)/)[1]),sum(SALE));near(amt((await prof(p)).S1),sum(PROF)-70);near(amt(await shown(p,'#ds-profit-total')),sum(PROF)-70);
});
run('What is owed to the supplier does not change with a discount',async p=>{
  const o=()=>p.evaluate(()=>{const t=_dsTotals(_dsRows()).S1;return[t.suitDue,t.shipDue,t.shortfall,t.shipCollected];});const a=await o();
  await p.evaluate(()=>{invoices.forEach(x=>x.discount=0);renderDSReport();});assert.deepEqual(await o(),a);assert.deepEqual((await nums(p,'Sale')).A,[1200]);
});
run('Excel shows the same Sale and Profit',async p=>{
  const c=await p.evaluate(async()=>{let b;window.vcSaveFile=x=>{b=x;};exportDSExcel();return(await b.text()).split('\n').map(l=>l.split(','));});
  const g=(id,h)=>c.find(x=>x[0]==='INV-'+id)[c[0].indexOf(h)];for(const k in SALE){assert.equal(+g(k,'Sale Price'),SALE[k][0],k);assert.equal(+g(k,'Profit'),PROF[k][0],k);}
  assert.equal(g('I','Sale Price'),'');assert.equal(g('I','Profit'),'-70');
});
run('Shares are exact to the paisa, also with two suppliers and a split line',async p=>{
  const r=await p.evaluate(()=>_dsRows().map(x=>Math.round(x.saleAmt*100)));assert.equal(r.reduce((s,x)=>s+x,0),300000+99999-10001);
},()=>[inv('A',[ds(),ds({dsSupId:'S2',dsSupName:'Bela Fabrics'}),ds({splitKey:'k'}),ds({unitPrice:333.33,qty:3,splitKey:'k'})],{shippingCost:100,discount:100.01})]);
run('Odd values: minus, text, blank or a free suit change nothing and never show NaN',async p=>{
  assert.deepEqual(await p.evaluate(()=>_dsRows().map(r=>r.saleAmt)),[1000,1000,1000,0]);assert.doesNotMatch(await p.locator('#ds-report-content').innerText(),/NaN/);assert.equal(await p.evaluate(()=>window.__x),undefined);
},()=>[inv('A',[ds()],{discount:-50}),inv('B',[ds()],{discount:'"><img src=x onerror="window.__x=1">'}),inv('C',[ds({disc:'x',discVal:'x'})],{discount:''}),inv('D',[ds({unitPrice:0})],{discount:50})]);
run('A coupon used on a new bill is saved inside the bill discount',async p=>{
  const r=await p.evaluate(()=>{document.getElementById('discount').value='20';window._vcCpnFormAmt=()=>150;return formDiscParts();});assert.equal(r.cpn,150);assert.equal(r.total,170);
});
run('Layout on a small phone',async p=>{assert.ok(await p.evaluate(()=>document.documentElement.scrollWidth-innerWidth)<=0);},null,{width:320,height:640});
(async()=>{let p=0,f=0;const only=process.env.ONLY;for(const t of tests){if(only&&!t.n.includes(only))continue;try{await t.f();p++;console.log('PASS '+t.n);}catch(e){f++;console.log('FAIL '+t.n+'\n   '+String(e.message).slice(0,500));}}console.log(p+' passed, '+f+' failed');process.exit(f?1:0);})();
