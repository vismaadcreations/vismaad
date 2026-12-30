// Test harness: loads index.html in headless Chromium with a fake Google Apps Script backend.
process.env.TZ='Asia/Kolkata'; // the owner's devices are in India: with UTC the app and the tests had different dates from midnight to 5:30 am
const {chromium}=require('/opt/node22/lib/node_modules/playwright');
const http=require('http'),fs=require('fs'),path=require('path');
const APP=process.env.APP||require('path').join(__dirname,'..','index.html');
function serve(){return new Promise(r=>{const srv=http.createServer((q,s)=>{const f=path.join(path.dirname(APP),decodeURIComponent(q.url.split('?')[0].split('#')[0]));const file=(q.url.split('?')[0]==='/'?APP:f);fs.readFile(file,(e,d)=>{if(e){s.writeHead(404);s.end();return;}s.writeHead(200,{'Content-Type':file.endsWith('.html')?'text/html':'application/octet-stream'});s.end(d);});});srv.listen(0,()=>r(srv));});}
// Fake backend. opts.failIds: Set of record ids always rejected. opts.maxUrl: GET URLs longer than this get HTTP 414.
// opts.hangWrites: write requests never answer. opts.failReadSheets: Set of sheet names whose action=read returns an error. opts.postOk: whether POST works.
function makeBackend(opts={}){
  const be={sheets:{Settings:[{id:'settings',address:'Addr 1',phone:'9999999999',gstin:'',updatedAt:'2026-01-01T00:00:00.000Z'}]},log:[],opts};
  be.handleGet=(url)=>{
    const u=new URL(url);const p=Object.fromEntries(u.searchParams);const cb=p.callback;
    const rec={method:'GET',action:p.action,sheet:p.sheet,len:url.length,url};
    if(be.opts.maxUrl&&url.length>be.opts.maxUrl){rec.status=414;be.log.push(rec);return{status:414,body:'URI too long'};}
    let res;
    if(be.opts.hangReads&&(p.action==='readAll'||p.action==='read')){rec.hung=true;be.log.push(rec);return null;}
    if(p.action==='readAll'){res={ok:true,sheets:be.sheets};}
    else if(p.action==='read'){if(be.opts.failReadSheets&&be.opts.failReadSheets.has(p.sheet))res={error:'read failed'};else res={rows:be.sheets[p.sheet]||[]};}
    else if(p.action==='write'||p.action==='writeBatch'){
      const recs=p.action==='write'?[JSON.parse(p.data)]:JSON.parse(p.data);
      rec.ids=recs.map(r=>String(r.id??r.prodNo));
      if(be.opts.hangWrites){rec.hung=true;be.log.push(rec);return null;}
      const bases=be.opts.oldGs?null:p.action==='write'?(p.base===undefined?null:[p.base]):(p.bases?JSON.parse(p.bases):null);rec.bases=bases;
      res=be.write(p.sheet,recs,p.action,bases);
    } else res={ok:true};
    be.log.push(rec);
    return{status:200,body:cb+'('+JSON.stringify(res)+')'};
  };
  // bases: change time each bill started from (Code.gs v21); a newer row is not written over and comes back
  be.write=(sheet,recs,action,bases)=>{
    const ms=v=>{const t=v?new Date(v).getTime():0;return isFinite(t)?t:0;};
    const results=recs.map((r,n)=>{
      const id=String(r.id??r.prodNo);
      if(be.opts.failIds&&be.opts.failIds.has(id))return{error:'rejected'};
      const arr=be.sheets[sheet]=be.sheets[sheet]||[];
      const k=r.id!==undefined?'id':'prodNo';
      const i=arr.findIndex(x=>String(x[k])===id);
      if(i>=0&&sheet==='Invoices'&&bases&&ms(bases[n])&&ms(arr[i].invUpdatedAt)>ms(bases[n]))return{error:'conflict',conflict:true,row:{...arr[i]}};
      if(i>=0)arr[i]=r;else arr.push(r);
      return{ok:true};
    });
    if(action==='write')return results[0].error?results[0]:{ok:true};
    // whole-request failure if any id rejected (simulates a request-level failure)
    if(results.some(x=>x.error&&!x.conflict))return{error:'rejected'};
    return{ok:true,results};
  };
  be.handlePost=(body)=>{
    const b=JSON.parse(body);const rec={method:'POST',action:b.action,sheet:b.sheet,hasToken:!!b.t};
    const recs=b.action==='write'?[b.data]:b.data;rec.ids=recs.map(r=>String(r.id??r.prodNo));
    if(!be.opts.postOk){rec.status=500;be.log.push(rec);return{status:500,body:'no'};}
    if(be.opts.hangWrites){rec.hung=true;be.log.push(rec);return null;}
    be.log.push(rec);
    return{status:200,body:JSON.stringify(be.write(b.sheet,recs,b.action,be.opts.oldGs?null:b.action==='write'?(b.base===undefined?null:[b.base]):(b.bases||null)))};
  };
  return be;
}
async function openApp(be,seed={},hooks={}){
  const srv=await serve();
  const browser=await chromium.launch();
  const ctx=await browser.newContext({viewport:{width:390,height:844},timezoneId:'Asia/Kolkata'});
  const page=await ctx.newPage();
  page.synced=false;page.on('request',q=>{if(q.isNavigationRequest()&&q.frame()===page.mainFrame())page.synced=false;else if(/[?&]action=readAll/.test(q.url()))page.synced=true;}); // has the first sync begun since the page was opened?
  page.errors=[];page.on('pageerror',e=>page.errors.push(e.message));
  await page.addInitScript(h=>{Object.assign(window,h);},hooks);
  await page.addInitScript(([seed])=>{
    if(sessionStorage.getItem('_seeded'))return;sessionStorage.setItem('_seeded','1');
    localStorage.clear();
    localStorage.setItem('vc_auth',JSON.stringify({t:'tok123',email:'a@b.c'}));
    localStorage.setItem('vc_s',JSON.stringify({address:'Addr 1',phone:'9999999999',bizName:'Test Biz'}));
    localStorage.setItem('vc_ds_ship50','"done"'); // the one-time Rs 50 fill (v15.27.0) runs only in its own test, which seeds '' here
    for(const [k,v] of Object.entries(seed))localStorage.setItem(k,JSON.stringify(v));
    if(window.__testHooks)window.__testHooks();
  },[seed]);
  await page.route(/script\.google(usercontent)?\.com/,async route=>{
    const req=route.request();
    let r;
    if(req.method()==='POST'){r=be.handlePost(req.postData()||'{}');if(r)r.headers={'Access-Control-Allow-Origin':'*','Content-Type':'application/json'};}
    else r=be.handleGet(req.url());
    if(be.opts.delayMs&&/write/.test(req.url()+(req.postData()||'')))await new Promise(x=>setTimeout(x,be.opts.delayMs));
    if(!r){/* hang */ return;}
    await route.fulfill({status:r.status,body:r.body,headers:r.headers||{'Content-Type':'application/javascript'}});
  });
  await page.route(/^https?:\/\/(?!127\.0\.0\.1|localhost)/,route=>{const u=route.request().url();if(/script\.google/.test(u))return route.fallback();return route.abort();});
  await page.goto('http://127.0.0.1:'+srv.address().port+'/',{waitUntil:'domcontentloaded'});
  page.close2=async()=>{await browser.close();srv.close();};
  return page;
}
// The app starts its first sync a second after it opens. On a busy computer that second is longer, and a test that only
// asked "is no sync running?" went on before the first sync had even begun. So: first wait for it to begin, then to end.
async function waitIdle(page,ms=20000){
  if(page.synced===false){const end=Date.now()+4000;while(Date.now()<end&&!page.synced)await page.waitForTimeout(25);}
  await page.waitForFunction(()=>typeof syncing!=='undefined'&&!syncing,null,{timeout:ms});}
function writes(be){return be.log.filter(l=>/write/.test(l.action||'')&&l.sheet!=='PopupState');}
function writtenIds(be){return writes(be).flatMap(l=>l.ids||[]);}
module.exports={makeBackend,openApp,waitIdle,writes,writtenIds};
