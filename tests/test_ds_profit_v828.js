// v15.28.0 Dropship Report: total profit on the supplier's card and under the table.
const {makeBackend,openApp,waitIdle}=require('./harness');const assert=require('assert');
const NOW=Date.now(),D=n=>new Date(NOW-n*864e5).toISOString().slice(0,10),T0=new Date(NOW-36e5).toISOString();
const ds=o=>Object.assign({prodNo:'',desc:'Suit',hsn:'540754',qty:1,unitPrice:1000,costPrice:600,discType:'rs',discVal:'',disc:0,dsSupId:'S1',dsSupName:'Amrit Textiles',dsDate:D(2),dsPaid:false,dsPaidDate:'',dsUpfront:false,dsShipPaid:false},o||{});
const inv=(id,items,o)=>Object.assign({id,invNo:'INV-'+id,invDate:D(2),grandTotal:1050,suitsTotal:1000,shipping:50,shippingCost:0,discount:0,invoiceStatus:'Active',custName:'Cust '+id,custState:'Punjab',
  dispatchMethod:'indiapost',tracking:'CP10000000'+(id.charCodeAt(0)%10)+'IN',itemsArr:items,updatedAt:T0,invUpdatedAt:T0},o||{});
const NP={tracking:''},CAN={invoiceStatus:'Cancelled'},RET={invoiceStatus:'Returned'},PAID={dsPaid:true,dsPaidDate:D(1)};
const INVS=()=>[
  inv('A',[ds()],{shippingCost:80}),                                  // 1000+50-600-80 = 370
  inv('B',[ds({...PAID,dsShipPaid:true})],{shippingCost:55}),         // paid makes no difference: 395
  inv('C',[ds({unitPrice:500})],{shippingCost:40,shipping:0}),        // loss: -140
  inv('D',[ds({costPrice:0,qty:2})],{shippingCost:40}),               // no cost price: 2 suits not counted
  inv('E',[ds()]),                                                    // no shipping amount: 1 not counted
  inv('F',[ds()],{...NP,dispatchMethod:'hand',shipping:0}),           // by hand, no courier: 400
  inv('G',[ds(),ds({dsSupId:'S2',dsSupName:'Bela Fabrics'})],{shippingCost:100}), // 375 each
  inv('H',[ds()],{...RET,shippingCost:70}),                           // returned: courier money lost, -70
  inv('I',[ds()],{...NP,...CAN}),                                     // cancelled before posting: 0
  inv('J',[ds()],{...CAN}),                                           // cancelled after posting, tariff not known: 1 not counted
];
const S1=370+395-140+400+375-70;
const tests=[];const T=(n,f)=>tests.push({n,f});
async function start(l,vp){
  l=l||INVS();const sup=[{id:'S1',name:'Amrit Textiles',updatedAt:T0},{id:'S2',name:'Bela Fabrics',updatedAt:T0}];
  const be=makeBackend();be.sheets.Invoices=JSON.parse(JSON.stringify(l));be.sheets.Suppliers=sup;
  const page=await openApp(be,{vc_inv:l,vc_sup:sup});if(vp)await page.setViewportSize(vp);
  await page.waitForTimeout(1500);await waitIdle(page,60000);await page.evaluate(()=>showSubPage('dsreport'));return{be,page};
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

run('Card: total profit for each supplier, returned courier money taken off',async p=>{
  const o=await prof(p);assert.equal(amt(o.S1),S1);assert.equal(amt(o.S2),375);assert.equal(await color(p,S),GREEN);
  assert.match(await card(p,'S1'),/Total profit \(before GST\)/);assert.match(await card(p,'S1'),/4 suits not counted/);assert.doesNotMatch(await card(p,'S2'),/not counted/);
});
run('Under the table: the same total as the cards, and how much was taken off for returned suits',async p=>{
  assert.equal(amt(await shown(p,U)),S1+375);const t=await shown(p,'#ds-profit-line');assert.match(t,/4 suits not counted/);assert.match(t,/₹70\.00 courier cost of cancelled or returned suits taken off/);
});
run('By-hand suits have no courier cost, so they show a profit',async p=>{assert.equal((await col(p,'Profit')).F[0],'₹400.00');});
run('Supplier and date filters are followed',async p=>{
  await p.selectOption('#ds-sup','S2');assert.deepEqual(Object.keys(await prof(p)),['S2']);assert.equal(amt(await shown(p,U)),375);assert.doesNotMatch(await shown(p,'#ds-profit-line'),/not counted|taken off/);
  await p.selectOption('#ds-sup','all');await p.evaluate(()=>{_dsDateFrom='2099-01-01';_dsFilter();});assert.deepEqual(await prof(p),{});assert.equal(await p.locator(U).count(),0);
});
run('Filling in the missing amount brings the suit in',async p=>{
  await p.evaluate(()=>{invoices.find(x=>x.id==='E').shippingCost=50;renderDSReport();});assert.equal(amt((await prof(p)).S1),S1+400);assert.match(await card(p,'S1'),/3 suits not counted/);
});
run('A loss is red with a minus sign',async p=>{
  assert.equal(amt((await prof(p)).S1),-140);assert.match((await prof(p)).S1,/^[-\u2212]|₹[-\u2212]/);assert.equal(await color(p,S),RED);assert.equal(await color(p,U),RED);
},()=>[INVS()[2]]);
run('Nothing can be counted: a dash, not zero; one suit is written as one suit',async p=>{
  assert.equal((await prof(p)).S1,'—');assert.equal(await shown(p,U),'—');assert.match(await card(p,'S1'),/1 suit not counted/);
},()=>[INVS()[4]]);
run('Only a returned suit: its courier cost is the loss, on the card',async p=>{assert.equal(amt((await prof(p)).S1),-70);assert.equal(await p.locator(U).count(),0);},()=>[INVS()[7]]);
run('Not on the Shipping dues tab, nor in the Missing details list',async p=>{
  await p.click('#dsd-tab-dues');assert.deepEqual(await prof(p),{});await p.click('#dsd-tab-art');
  await p.evaluate(()=>{_dsMissOnly=true;renderDSReport();});assert.equal(await p.locator(U).count(),0);
});
run('Paise add up exactly',async p=>{assert.equal(amt((await prof(p)).S1),1400.01);},()=>[inv('A',[ds({unitPrice:1000.01}),ds(),ds()],{shippingCost:100,shipping:300.00})]);
run('Excel: the Profit column adds up to the same total',async p=>{
  const c=await p.evaluate(async()=>{let b;window.vcSaveFile=x=>{b=x;};exportDSExcel();return(await b.text()).split('\n').map(l=>l.split(','));});
  const i=c[0].indexOf('Profit'),g=id=>c.find(x=>x[0]==='INV-'+id)[i];assert.equal(g('H'),'-70');assert.equal(g('F'),'400');assert.equal(g('E'),'');assert.equal(g('J'),'');
  near(c.slice(1).reduce((s,x)=>s+(+x[i]||0),0),S1+375);
});
run('Security: hostile names, ids and amounts run nothing and break nothing',async p=>{
  assert.equal(await p.evaluate(()=>window.__x),undefined);assert.equal(await p.locator('#ds-report-content img').count(),0);assert.ok(!/NaN/.test(await p.locator('#ds-report-content').innerText()));
},()=>{const X='"><img src=x onerror="window.__x=1">';return[inv('A',[ds({desc:X,dsSupId:X,dsSupName:X,unitPrice:X,costPrice:'600<b>'})],{shipping:X,shippingCost:'9'+X}),inv('B',[ds({unitPrice:'NaN',dsSupId:'__proto__'})],{...RET,shippingCost:'x'})];});
for(const [n,vp] of [['phone',{width:390,height:844}],['small phone',{width:320,height:640}],['computer',{width:1366,height:768}]])run('Layout on '+n,async p=>{
  assert.ok(await p.evaluate(()=>document.documentElement.scrollWidth-innerWidth)<=0);
  for(const s of [S,U]){await p.locator(s).scrollIntoViewIfNeeded();const b=await p.locator(s).boundingBox();assert.ok(b.x>=0&&b.x+b.width<=vp.width+1,s);
    if(process.env.SHOTS){await p.waitForTimeout(500);await p.screenshot({path:process.env.SHOTS+'/profit_'+(s===S?'card':'table')+'_'+n.replace(' ','_')+'.png'});}}
},null,vp);
(async()=>{let p=0,f=0;const only=process.env.ONLY;for(const t of tests){if(only&&!t.n.includes(only))continue;try{await t.f();p++;console.log('PASS '+t.n);}catch(e){f++;console.log('FAIL '+t.n+'\n   '+String(e.message).slice(0,500));}}console.log(p+' passed, '+f+' failed');process.exit(f?1:0);})();
