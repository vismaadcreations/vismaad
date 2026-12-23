// v15.12.0: More page "Sheet backup" card (Code.gs v15 backupStatus / backupNow).
const {makeBackend,openApp,waitIdle}=require('./harness');const assert=require('assert');
const NOW=Date.now(),iso=ms=>new Date(ms).toISOString();
const PH={width:390,height:844},SM={width:360,height:600},LP={width:1366,height:720};
const pad=n=>String(n).padStart(2,'0');const dmy=ms=>{const d=new Date(ms);return pad(d.getDate())+'-'+pad(d.getMonth()+1)+'-'+d.getFullYear();};
const tests=[];const T=(n,f)=>tests.push({n,f});
// bk: {last, count, err, errAt, now:{...answer}, hang:Set(actions)}
async function start(vp=PH,bk={},hooks={}){
  const be=makeBackend();be.bk=Object.assign({last:iso(NOW-2*864e5),count:3,err:'',errAt:''},bk);be.bkCalls=[];
  const orig=be.handleGet;
  be.handleGet=url=>{const u=new URL(url);const a=u.searchParams.get('action');const cb=u.searchParams.get('callback');
    if(a==='backupStatus'||a==='backupNow'){be.bkCalls.push({a,t:u.searchParams.get('t')});
      if(be.bk.hang&&be.bk.hang.has(a))return null;
      let res;
      if(a==='backupStatus')res={ok:true,on:true,last:be.bk.last,count:be.bk.count,keep:8,err:be.bk.err,errAt:be.bk.errAt,running:false,day:'Sunday',hour:3};
      else res=be.bk.nowAnswer||(be.bk.last=iso(Date.now()),be.bk.count=Math.min(8,be.bk.count+1),{ok:true,last:be.bk.last,count:be.bk.count,keep:8});
      return{status:200,body:cb+'('+JSON.stringify(res)+')'};}
    return orig(url);};
  const page=await openApp(be,{},hooks);page.be=be;
  await page.setViewportSize(vp);await page.waitForTimeout(1200);await waitIdle(page,60000);return page;}
const more=async p=>{await p.evaluate(()=>{showPage('more',document.getElementById('bnav-more'));});await p.waitForTimeout(400);};
const txt=p=>p.innerText('#vc-bk-card');
const fits=p=>p.evaluate(()=>document.getElementById('scroll-area').scrollWidth<=document.getElementById('scroll-area').clientWidth+1);
const with_=(n,vp,bk,f,hooks)=>T(n,async()=>{const p=await start(vp,bk,hooks);try{await f(p);assert.deepEqual(p.errors,[])}finally{await p.close2()}});

// ── unit-level (rendering of the answer) ──
with_('shows the last backup (dd-mm-yyyy), copies kept and the Sunday schedule',PH,{},async p=>{await more(p);await p.waitForFunction(()=>/Last backup/.test(document.getElementById('vc-bk-card').innerText));
  const t=await txt(p);assert.ok(t.includes(dmy(NOW-2*864e5)),t);assert.match(t,/3 of 8/);assert.match(t,/Sunday/);assert.doesNotMatch(t,/No backup in the last 8 days/)});
with_('never backed up: says so and asks for a tap',PH,{last:'',count:0},async p=>{await more(p);await p.waitForFunction(()=>/No backup yet/.test(document.getElementById('vc-bk-card').innerText));
  assert.match(await txt(p),/Back up now/)});
with_('last backup older than 8 days: amber warning',PH,{last:iso(NOW-9*864e5)},async p=>{await more(p);await p.waitForFunction(()=>/No backup in the last 8 days/.test(document.getElementById('vc-bk-card').innerText))});
with_('a problem recorded on the sheet side is shown with its time',PH,{err:'Drive is full',errAt:iso(NOW-3600e3)},async p=>{await more(p);await p.waitForFunction(()=>/Drive is full/.test(document.getElementById('vc-bk-card').innerText));
  assert.match(await txt(p),/Last problem/)});

// ── integration ──
with_('Back up now: one call, success message, card updated; a double tap makes only one call',PH,{},async p=>{await more(p);await p.waitForSelector('#vc-bk-now');
  await p.evaluate(()=>{document.getElementById('vc-bk-now').click();document.getElementById('vc-bk-now').click();});
  await p.waitForFunction(()=>/Backup made/.test(document.getElementById('vc-bk-card').innerText),null,{timeout:10000});
  assert.equal(p.be.bkCalls.filter(c=>c.a==='backupNow').length,1);const t=await txt(p);assert.ok(t.includes(dmy(NOW)),t);assert.match(t,/4 of 8/)});
with_('Back up now while a copy was just made: says it was already done',PH,{nowAnswer:{ok:true,skipped:true,last:iso(NOW-60e3),count:3,keep:8}},async p=>{await more(p);await p.click('#vc-bk-now');
  await p.waitForFunction(()=>/already/i.test(document.getElementById('vc-bk-msg').innerText),null,{timeout:10000})});
with_('Back up now fails: plain red message; the button works again',PH,{nowAnswer:{ok:false,error:'Drive is full'}},async p=>{await more(p);await p.click('#vc-bk-now');
  await p.waitForFunction(()=>/did not work/.test(document.getElementById('vc-bk-msg').innerText),null,{timeout:10000});
  assert.match(await p.innerText('#vc-bk-msg'),/Drive is full/);assert.equal(await p.isDisabled('#vc-bk-now'),false)});
with_('no answer from the sheet (status): says it could not check; Back up now still offered',PH,{hang:new Set(['backupStatus'])},async p=>{await more(p);
  await p.waitForFunction(()=>/Could not check/.test(document.getElementById('vc-bk-card').innerText),null,{timeout:10000});assert.ok(await p.isVisible('#vc-bk-now'))},{_vcBkTimeoutMs:1500});
with_('no answer to Back up now: stops waiting, says so, button usable again',PH,{hang:new Set(['backupNow'])},async p=>{await more(p);await p.click('#vc-bk-now');
  await p.waitForFunction(()=>/No answer/.test(document.getElementById('vc-bk-msg').innerText),null,{timeout:10000});assert.equal(await p.isDisabled('#vc-bk-now'),false)},{_vcBkTimeoutMs:1500});
with_('opening More again soon does not ask the sheet again (one status call in 5 minutes)',PH,{},async p=>{await more(p);await p.waitForFunction(()=>/Last backup/.test(document.getElementById('vc-bk-card').innerText));
  await p.evaluate(()=>showPage('dash',document.getElementById('bnav-dash')));await more(p);await p.evaluate(()=>showPage('dash',document.getElementById('bnav-dash')));await more(p);
  assert.equal(p.be.bkCalls.filter(c=>c.a==='backupStatus').length,1)});
with_('the last answer is remembered on the device: shown at once next time, before the sheet answers',PH,{hang:new Set(['backupStatus'])},async p=>{
  await p.evaluate(()=>localStorage.setItem('vc_bk_status',JSON.stringify({at:Date.now()-3600e3,r:{ok:true,on:true,last:new Date(Date.now()-864e5).toISOString(),count:5,keep:8,err:''}})));
  await more(p);await p.waitForFunction(()=>/5 of 8/.test(document.getElementById('vc-bk-card').innerText),null,{timeout:3000})},{_vcBkTimeoutMs:60000});
with_('the spec header carries a version (bumped with every change)',PH,{},async p=>{const v=await p.evaluate(()=>document.documentElement.outerHTML.slice(0,400));assert.match(v,/APP: Vismaad Creations v\d+\.\d+\.\d+/)});

// ── phone and computer sizes ──
for(const [l,vp] of [['phone',PH],['small phone',SM],['laptop',LP]]){
  with_('fits on '+l+': no sideways scroll, button full height for that screen',vp,{err:'A long problem text '.repeat(12)},async p=>{await more(p);await p.waitForFunction(()=>/Last problem/.test(document.getElementById('vc-bk-card').innerText));
    await p.locator('#vc-bk-card').scrollIntoViewIfNeeded();assert.ok(await fits(p));const b=await p.locator('#vc-bk-now').boundingBox();const need=vp===LP?36:44; /* laptop: the app's own compact button height (owner's choice) */assert.ok(b.height>=need,'height '+b.height);
    const c=await p.locator('#vc-bk-card').boundingBox();assert.ok(c.x>=0&&c.x+c.width<=vp.width+1,'card inside the screen')});
}

// ── security ──
with_('security: text from the sheet is shown as text, never run (error and dates)',PH,{err:'<img src=x onerror="window.__pwn=1">',errAt:'<b>x</b>',last:'<script>window.__pwn=2</script>'},async p=>{await more(p);
  await p.waitForFunction(()=>/onerror/.test(document.getElementById('vc-bk-card').innerText));
  assert.equal(await p.evaluate(()=>window.__pwn),undefined);assert.equal(await p.locator('#vc-bk-card img').count(),0);assert.equal(await p.locator('#vc-bk-card b').count(),0)});
with_('security: Back up now error text is shown as text',PH,{nowAnswer:{ok:false,error:'<img src=x onerror="window.__pwn=3">'}},async p=>{await more(p);await p.click('#vc-bk-now');
  await p.waitForFunction(()=>/onerror/.test(document.getElementById('vc-bk-msg').innerText),null,{timeout:10000});assert.equal(await p.evaluate(()=>window.__pwn),undefined)});
with_('security: the calls carry the sign-in token (the sheet refuses them without it)',PH,{},async p=>{await more(p);await p.click('#vc-bk-now');
  await p.waitForFunction(()=>/Backup made/.test(document.getElementById('vc-bk-msg').innerText),null,{timeout:10000});assert.ok(p.be.bkCalls.every(c=>c.t==='tok123'),JSON.stringify(p.be.bkCalls))});
with_('security: a strange answer (not an object, huge count) does not break the page',PH,{nowAnswer:{ok:true,last:'not a date',count:1e9}},async p=>{await more(p);await p.click('#vc-bk-now');
  await p.waitForFunction(()=>!document.getElementById('vc-bk-now').disabled,null,{timeout:10000});assert.ok(await p.isVisible('#vc-bk-card'))});

(async()=>{let pass=0,fail=0;const only=process.env.ONLY?new RegExp(process.env.ONLY):null;
  for(const t of tests){if(only&&!only.test(t.n))continue;try{await t.f();pass++;console.log('PASS',t.n);}catch(e){fail++;console.log('FAIL',t.n,'\n   ',e.message.split('\n')[0]);}}
  console.log(`\n${pass} passed, ${fail} failed`);process.exit(fail?1:0);})();
