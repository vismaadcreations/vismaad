// v15.37.0: "Say the bill" is gone; Walk-in and Online billing work as before without it. Made-up data only.
const {makeBackend,openApp,waitIdle}=require('./harness');const assert=require('assert');
const fs=require('fs'),path=require('path');
const SRC=fs.readFileSync(process.env.APP||path.join(__dirname,'..','index.html'),'utf8');
const P=(no,name,sell,qty)=>({prodNo:no,name,fabric:'Silk',sellPrice:sell,cost:Math.round(sell*0.6),qty,qtyOriginal:qty,dateAdded:'2026-11-01',variants:[],updatedAt:'2026-12-01T00:00:00Z'});
const STK=[P(145,'Organza Print',1850,3),P(146,'Banarasi Brocade',2450,1)];
const tests=[];const T=(n,f)=>tests.push({n,f});
const app=(n,vp,f)=>T(n,async()=>{
  const be=makeBackend();be.sheets.Inventory=STK.map(p=>Object.assign({},p,{variants:'[]'}));
  const p=await openApp(be,{vc_stk:STK});
  try{await p.setViewportSize(vp);await p.waitForTimeout(1200);await waitIdle(p,60000);
    await p.evaluate(()=>showPage('invoice',document.getElementById('bnav-invoice')||null));await p.waitForTimeout(300);
    await f(p);assert.deepEqual(p.errors,[]);
  }finally{await p.close2();}
});
T('no "Say the bill" code, box or styling is left in the app',async()=>{
  const code=SRC.replace(/<!--[\s\S]*?-->/,''); // the change history at the top may name it
  assert.ok(!/vc-vb|vcVb|VB_[A-Z]+|Say the bill|SpeechRecognition/i.test(code));
});
for(const [d,vp] of [['phone',{width:390,height:844}],['laptop',{width:1366,height:720}]])
app('bill page on a '+d+': no box in Walk-in or Online, nothing wider than the screen',vp,async p=>{
  for(const m of ['walk','online']){await p.evaluate(m=>vcFormMode(m),m);await p.waitForTimeout(150);
    assert.equal(await p.locator('#page-invoice').getByText('Say the bill').count(),0);
    assert.ok(await p.evaluate(()=>document.documentElement.scrollWidth<=innerWidth+1));}
});
app('walk-in: two suits by number fill name and price, total adds up, and the bill is saved',{width:390,height:844},async p=>{
  const id=await p.evaluate(()=>items[0].id);await p.fill('#iprod-'+id,'145');
  await p.getByRole('button',{name:'+ Add Suit'}).click();
  const id2=await p.evaluate(()=>items[1].id);await p.fill('#iprod-'+id2,'146');await p.waitForTimeout(300);
  assert.deepEqual(await p.evaluate(()=>items.map(i=>[Number(i.prodNo),Number(i.unitPrice)])),[[145,1850],[146,2450]]);
  assert.match(await p.textContent('#summary-box'),/4,300/);
  await p.fill('#vc-pay-cash','4300');
  await p.evaluate(()=>{S.gstin='03AAAAA0000A1Z5';_invSyncedThisSession=true;});
  await p.locator('#ui-invbar').getByRole('button',{name:'Generate Invoice'}).click();await p.waitForTimeout(1500);
  const b=await p.evaluate(()=>invoices.map(i=>[i.custName,Number(i.grandTotal),(i.itemsArr||[]).length]));
  assert.deepEqual(b,[['Walk-in customer',4300,2]]);
  assert.deepEqual(await p.evaluate(()=>inventory.map(x=>Number(x.qty))),[2,0]);
});
(async()=>{let bad=0;for(const t of tests){try{await t.f();console.log('PASS',t.n);}catch(e){bad++;console.log('FAIL',t.n,'\n   ',String(e.stack||e).split('\n').slice(0,10).join('\n    '));}}
console.log((tests.length-bad)+'/'+tests.length+' passed');process.exit(bad?1:0);})();
