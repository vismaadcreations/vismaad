// v14.86.0: the Excel reader (SheetJS 0.20.3) loads only if its fingerprint matches (Subresource Integrity).
const {makeBackend,openApp,waitIdle}=require('./harness');
const assert=require('assert');const path=require('path');
const GOOD=path.join(__dirname,'vendor','xlsx.full.min.js'); // genuine 0.20.3 from cdn.sheetjs.com
const tests=[];const T=(n,f)=>tests.push({n,f});
async function start(tampered){
  const be=makeBackend();const page=await openApp(be,{vc_inv:[],vc_tracking:{}});
  await page.route(/cdn\.sheetjs\.com/,r=>tampered
    ?r.fulfill({body:'window.XLSX={hacked:true};window.__pwned=1;',headers:{'Content-Type':'application/javascript','Access-Control-Allow-Origin':'*'}})
    :r.fulfill({path:GOOD,headers:{'Content-Type':'application/javascript','Access-Control-Allow-Origin':'*'}}));
  await page.waitForTimeout(1500);await waitIdle(page,60000);
  await page.evaluate(()=>{window.__t=[];const o=toast;window.toast=(m,d)=>{window.__t.push(m);o(m,d);};});
  return page;
}
const LOADERS={ensureXLSX:'cb=>ensureXLSX(cb)',vcLoadXlsx:'cb=>vcLoadXlsx(cb)'};
for(const [name,call] of Object.entries(LOADERS)){
  T(name+': genuine file loads, with integrity and crossorigin set',async()=>{
    const page=await start(false);
    try{
      const r=await page.evaluate(async c=>{const f=eval(c);await new Promise(res=>{f(res);setTimeout(res,8000);});
        const s=[...document.scripts].find(x=>/cdn\.sheetjs\.com/.test(x.src));
        return{ok:!!(window.XLSX&&window.XLSX.utils),integ:s&&s.integrity,co:s&&s.crossOrigin};},call);
      assert.ok(r.ok,'XLSX ready');assert.match(r.integ||'',/^sha384-/);assert.equal(r.co,'anonymous');
    }finally{await page.close2();}
  });
  T(name+': a tampered file is refused and a message shown',async()=>{
    const page=await start(true);
    try{
      const r=await page.evaluate(async c=>{const f=eval(c);let called=false;await new Promise(res=>{f(()=>{called=true;res();});setTimeout(res,4000);});
        return{called,pwned:window.__pwned,x:!!window.XLSX,t:window.__t.join('|')};},call);
      assert.equal(r.pwned,undefined,'tampered code never ran');assert.equal(r.x,false);assert.equal(r.called,false);
      assert.ok(r.t.length>0,'error message shown');
    }finally{await page.close2();}
  });
}
T('Every place that loads the Excel reader uses the integrity check',async()=>{
  const s=require('fs').readFileSync(process.env.APP||require('path').join(__dirname,'..','index.html'),'utf8');
  const srcs=(s.match(/cdn\.sheetjs\.com\/xlsx-[^'"]+/g)||[]);
  assert.equal(srcs.length,1,'the address is written once (XLSX_SRC)');
  const sets=(s.match(/s\.src=XLSX_SRC;s\.integrity=XLSX_SRI;s\.crossOrigin='anonymous';/g)||[]).length;
  assert.equal(sets,3,'all three loaders');
});
(async()=>{let pass=0,fail=0;for(const t of tests){try{await t.f();pass++;console.log('PASS',t.n);}catch(e){fail++;console.log('FAIL',t.n,'\n   ',e.message.split('\n')[0]);}}
console.log(`\n${pass} passed, ${fail} failed`);process.exit(fail?1:0);})();
