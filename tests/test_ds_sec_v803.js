// v15.2.1: bill numbers on the Home page are plain text; formula-like text in the Dropship report file is plain text.
const {makeBackend,openApp,waitIdle}=require('./harness');const assert=require('assert');
const T0=new Date(Date.now()-36e5).toISOString(),d=T0.slice(0,10);
const X='"><img src=x onerror="window.__x=1">';
const inv=(id,o,i)=>Object.assign({id,invNo:'INV-'+id,invDate:d,grandTotal:1000,shipping:50,shippingCost:9,discount:0,invoiceStatus:'Active',custName:'C '+id,custState:'Punjab',dispatchMethod:'indiapost',tracking:'CP111111111IN',updatedAt:T0,invUpdatedAt:T0,
  itemsArr:[Object.assign({desc:'Suit',qty:1,unitPrice:1000,costPrice:5,dsSupId:'S1',dsSupName:'Amrit',dsDate:d},i||{})]},o||{});
const tests=[];const T=(n,f)=>tests.push({n,f});
async function start(l){const be=makeBackend();be.sheets.Invoices=JSON.parse(JSON.stringify(l));const p=await openApp(be,{vc_inv:l});await p.waitForTimeout(1500);await waitIdle(p,60000);return p;}
T('Home: code hidden in a bill number or date is shown as text and does not run',async()=>{
  const p=await start([inv('A',{invNo:X}),inv('B',{invDate:'2026-12-20'+X}),inv('C',{invNo:'A&B/<1>'}),inv('D',{invNo:''}),inv('E')]);
  try{const t=await p.locator('#dash-orders').innerText();
    assert.equal(await p.evaluate(()=>window.__x),undefined);assert.equal(await p.locator('#dash-orders img').count(),0);
    assert.ok(t.includes(X));assert.ok(t.includes('A&B/<1>'));assert.ok(t.includes('INV-E'));assert.match(t,/C D\s*([📦\uE900-\uE9FF] DS)?\s*— ·/u);assert.deepEqual(p.errors,[]);
  }finally{await p.close2();}
});
T('Dropship report file: formula-like text is plain text, numbers and normal names unchanged',async()=>{
  const p=await start([inv('A',{custName:'=HYPERLINK("http://x","hi")'}),inv('B',{custName:'+91 Buyer',invNo:'@SUM(1)'}),inv('C',{custName:'Meena, "Rani"',shippingCost:2000}),inv('D',{custName:'\t=1+1'}),inv('E',{custName:'Two\nlines'},{desc:'-2+3'})]);
  try{
    const r=await p.evaluate(async()=>{let b;window.vcSaveFile=x=>{b=x;};exportDSExcel();const t=await b.text();
      const out=[];let row=[],c='',q=false;for(let i=0;i<t.length;i++){const h=t[i];if(q){if(h==='"'){if(t[i+1]==='"'){c+='"';i++;}else q=false;}else c+=h;}else if(h==='"')q=true;else if(h===','){row.push(c);c='';}else if(h==='\n'){row.push(c);out.push(row);row=[];c='';}else c+=h;}
      row.push(c);out.push(row);return out;});
    assert.equal(r.length,6);r.forEach(x=>assert.equal(x.length,r[0].length));
    const col=n=>r.slice(1).map(x=>x[r[0].indexOf(n)]);
    assert.deepEqual(col('Customer'),['\'=HYPERLINK("http://x","hi")',"'+91 Buyer",'Meena, "Rani"',"'\t=1+1",'Two\nlines']);
    assert.equal(col('Invoice')[1],"'@SUM(1)");assert.equal(col('Article')[4],"'-2+3");
    assert.equal(col('Profit (incl ship)')[2],'-955','a loss stays a number');assert.equal(col('Courier Cost')[0],'9');
  }finally{await p.close2();}
});
(async()=>{let p=0,f=0;for(const t of tests){try{await t.f();p++;console.log('PASS '+t.n);}catch(e){f++;console.log('FAIL '+t.n+'\n   '+String(e.message).slice(0,500));}}console.log(p+' passed, '+f+' failed');process.exit(f?1:0);})();
