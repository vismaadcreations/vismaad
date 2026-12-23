// v14.94.0: iPhone widget. More > Tools > iPhone widget makes a widget key (Code.gs v10) and a ready-made Scriptable
// script. The script itself is run here with a fake Scriptable, in all widget sizes, online, offline and switched off.
const {makeBackend,openApp,waitIdle}=require('./harness');
const assert=require('assert'),vm=require('vm');
const KEY='0123456789abcdef0123456789abcdef0123456789abcdef',KEY2='f'.repeat(48);
const tests=[];const T=(n,f)=>tests.push({n,f});

function widgetBackend(){
  const be=makeBackend();const base=be.handleGet;be.wg={on:false,keys:[KEY,KEY2],calls:[]};
  be.handleGet=url=>{
    const u=new URL(url),p=Object.fromEntries(u.searchParams);
    if(/^widget/.test(p.action||'')){
      be.wg.calls.push({action:p.action,t:p.t,url});
      let res;
      if(p.t!=='tok123')res={error:'Sign-in required',authRequired:true};
      else if(p.action==='widgetStatus')res={ok:true,on:be.wg.on};
      else if(p.action==='widgetKey'){be.wg.on=true;res={ok:true,key:be.wg.keys.shift()};}
      else if(p.action==='widgetOff'){be.wg.on=false;res={ok:true,on:false};}
      if(be.wg.fail)res={error:'Busy'};
      return{status:200,body:p.callback+'('+JSON.stringify(res)+')'};
    }
    return base(url);
  };
  return be;
}
async function start(vp,seed){
  const be=widgetBackend();const page=await openApp(be,seed||{});
  if(vp)await page.setViewportSize(vp);
  await page.waitForTimeout(1200);await waitIdle(page,60000);
  page.on('dialog',d=>d.accept());
  return{be,page};
}
// tap a button; if the app asks to confirm, tap OK
async function tap(page,sel){await page.locator(sel).click();await page.waitForTimeout(150);
  if(await page.evaluate(()=>document.getElementById('confirm-modal').classList.contains('open')))await page.locator('#confirm-modal-ok').click();}
async function openWidgetPage(page){
  await page.evaluate(()=>showPage('more'));await page.waitForTimeout(200);
  await page.locator('#vc-wg-row').click();await page.waitForSelector('#vc-wg-page');await page.waitForTimeout(400);
}

const {runScript,allText}=require('./scriptable_fake');
const ANSWER={ok:true,date:'2026-12-16',at:'2026-12-16T08:30:00.000Z',sales:{n:5,amt:123456.5},toBill:{n:2,amt:3499.97},toSend:3,ipPending:12};

// ── unit ──
T('Unit: script holds the app link, this key and the widget link; bad keys make no script',async()=>{
  const{page}=await start();
  try{
    const r=await page.evaluate(([k])=>({s:vcWgScript(k),bad:[vcWgScript(''),vcWgScript('abc'),vcWgScript(k.toUpperCase()),vcWgScript(k+'"'),vcWgScript('";alert(1);//'+'a'.repeat(40))],url:SCRIPT_URL}),[KEY]);
    assert.ok(r.s.includes(JSON.stringify(r.url+'?action=widget&k='+KEY)),'widget link with key');
    assert.ok(r.s.includes('https://vismaadcreations.github.io/vismaad/'),'opens the app');
    assert.deepEqual(r.bad,['','','','','']);
  }finally{await page.close2();}
});
T('Unit: rupee amounts in the widget use Indian grouping',async()=>{
  const{page}=await start();
  try{
    const s=await page.evaluate(k=>vcWgScript(k),KEY);
    const o=await runScript(s,{family:'large',answer:Object.assign({},ANSWER,{sales:{n:1,amt:1234567.891},toBill:{n:1,amt:0.5}})}); // v14.95.0: amounts received show on the large tile
    const t=allText(o);assert.match(t,/₹12,34,567 \| \.89/);assert.match(t,/₹0\.50/); // v14.98.0: paise drawn smaller, as their own text
  }finally{await page.close2();}
});

// ── integration in a real browser ──
for(const [label,vp] of [['phone',{width:390,height:844}],['computer',{width:1280,height:800}]]){
  T('Make key ('+label+'): page shows off, Make widget key gives the script and Copy; key kept on this device only',async()=>{
    const{be,page}=await start(vp);
    try{
      await openWidgetPage(page);
      assert.match(await page.locator('#vc-wg-status').innerText(),/not set up/i);
      await tap(page,'#vc-wg-make');await page.waitForSelector('#vc-wg-script');await page.waitForTimeout(200);
      const scr=await page.locator('#vc-wg-script').innerText();
      assert.ok(scr.includes(KEY),'script shows the new key');
      assert.match(await page.locator('#vc-wg-status').innerText(),/on/i);
      assert.ok(await page.locator('#vc-wg-copy').isVisible());
      assert.equal(await page.evaluate(()=>JSON.parse(localStorage.getItem('vc_widget_key'))),KEY);
      // never sent to the sheet
      assert.ok(!be.log.some(l=>/write/.test(l.action||'')&&l.url&&l.url.includes(KEY)),'key not uploaded');
      // the page fits the screen; buttons are big enough to tap (44 on phone; laptop uses the app's compact 36px buttons)
      const sw=await page.evaluate(()=>document.getElementById('sub-page-scroll').scrollWidth<=document.getElementById('sub-page-scroll').clientWidth+1);
      assert.ok(sw,'no sideways scrolling');
      for(const id of ['#vc-wg-make','#vc-wg-copy','#vc-wg-off']){const b=await page.locator(id).boundingBox();assert.ok(b&&b.height>=(vp.width<768?44:32)&&b.x>=0&&b.x+b.width<=vp.width,id+' size/position');}
      // steps mention Scriptable and the App Store link
      const txt=await page.locator('#vc-wg-page').innerText();assert.match(txt,/Scriptable/);
      assert.ok(await page.locator('#vc-wg-page a[href^="https://apps.apple.com/"]').count()>=1);
      assert.deepEqual(page.errors,[]);
    }finally{await page.close2();}
  });
}
T('Reopen: the script comes back from this device; a new key replaces it; Switch off removes it',async()=>{
  const{be,page}=await start();
  try{
    await openWidgetPage(page);await tap(page,'#vc-wg-make');await page.waitForSelector('#vc-wg-script');
    await page.evaluate(()=>closeSubPage());await openWidgetPage(page);
    assert.ok((await page.locator('#vc-wg-script').innerText()).includes(KEY));
    assert.match(await page.locator('#vc-wg-make').innerText(),/new key/i);
    await tap(page,'#vc-wg-make');await page.waitForTimeout(600);
    const s2=await page.locator('#vc-wg-script').innerText();assert.ok(s2.includes(KEY2)&&!s2.includes(KEY),'new key replaces old');
    await tap(page,'#vc-wg-off');await page.waitForTimeout(600);
    assert.equal(be.wg.on,false);
    assert.equal(await page.locator('#vc-wg-script').count(),0);
    assert.equal(await page.evaluate(()=>localStorage.getItem('vc_widget_key')),null);
    assert.match(await page.locator('#vc-wg-status').innerText(),/not set up/i);
  }finally{await page.close2();}
});
T('Another device: key on but not on this device -> says so, offers new key, no script',async()=>{
  const{be,page}=await start();
  try{
    be.wg.on=true;await openWidgetPage(page);
    assert.match(await page.locator('#vc-wg-status').innerText(),/another device|new key/i);
    assert.equal(await page.locator('#vc-wg-script').count(),0);
  }finally{await page.close2();}
});
T('Errors: server busy or offline shows a message and keeps the page usable',async()=>{
  const{be,page}=await start();
  try{
    be.wg.fail=true;await openWidgetPage(page);
    await tap(page,'#vc-wg-make');await page.waitForTimeout(800);
    assert.match(await page.locator('#vc-wg-msg').innerText(),/could not|busy|try again/i);
    assert.equal(await page.locator('#vc-wg-script').count(),0);
    assert.deepEqual(page.errors,[]);
  }finally{await page.close2();}
});

// ── the Scriptable script ──
T('Script: small, medium and Lock Screen widgets show the four numbers; tap opens the app; refresh set',async()=>{
  const{page}=await start();
  try{
    const s=await page.evaluate(k=>vcWgScript(k),KEY);
    for(const fam of ['small','medium','large','accessoryRectangular']){
      const o=await runScript(s,{family:fam,answer:ANSWER});
      const t=allText(o);
      assert.ok(o.set&&o.done,fam+': widget set');
      assert.match(t,/₹1,23,456\.50|₹1,23,45[67]\b/,fam+' sales amount'); // v14.95.0: small and Lock Screen show whole rupees
      assert.match(t,/\b2\b/);assert.match(t,/\b3\b/);if(fam==='medium'||fam==='large'){assert.match(t,/\b5\b/,fam+' bills');assert.match(t,/\b12\b/);} // v14.95.0: small and Lock Screen leave out India Post
      assert.equal(o.widget.url,'https://vismaadcreations.github.io/vismaad/');
      assert.ok(o.widget.refreshAfterDate instanceof Date&&o.widget.refreshAfterDate-Date.now()<=16*60000);
      assert.ok(o.requests[0].includes('action=widget&k='+KEY));
      if(fam!=='accessoryRectangular')assert.match(t,/Today/i); // v14.95.0: "Today" heads the sales
    }
    const inl=await runScript(s,{family:'accessoryInline',answer:ANSWER});assert.ok(inl.set&&inl.texts.length>=1);
    const app=await runScript(s,{inWidget:false,answer:ANSWER});assert.ok(app.done,'runs inside Scriptable too (preview)');
  }finally{await page.close2();}
});
T('Script: offline shows the last numbers with their time; no saved numbers says it could not load',async()=>{
  const{page}=await start();
  try{
    const s=await page.evaluate(k=>vcWgScript(k),KEY);
    const first=await runScript(s,{family:'medium',answer:ANSWER});
    const off=await runScript(s,{family:'medium',throwNet:true,cache:first.files});
    const t=allText(off);assert.match(t,/₹1,23,456 \| \.50/); // v14.98.0: paise as their own textassert.match(t,/offline|last/i);
    const none=await runScript(s,{family:'small',throwNet:true});assert.match(allText(none),/could not load/i);
    assert.equal(none.widget.url,'https://vismaadcreations.github.io/vismaad/');
  }finally{await page.close2();}
});
T('Script: key switched off -> tells you to make a new key in the app (old numbers not shown as current)',async()=>{
  const{page}=await start();
  try{
    const s=await page.evaluate(k=>vcWgScript(k),KEY);
    const first=await runScript(s,{family:'medium',answer:ANSWER});
    const o=await runScript(s,{family:'medium',answer:{error:'Not allowed'},cache:first.files});
    const t=allText(o);assert.match(t,/switched off|new key/i);assert.ok(!/1,23,456/.test(t));
  }finally{await page.close2();}
});

// ── security ──
T('Security: odd server answers (text in numbers, script tags, huge values, missing fields) never break the widget',async()=>{
  const{page}=await start();
  try{
    const s=await page.evaluate(k=>vcWgScript(k),KEY);
    for(const ans of [{ok:true},{ok:true,sales:{n:'<b>x</b>',amt:'abc'},toBill:null,toSend:'9; DROP',ipPending:-4},{ok:true,sales:{n:1e20,amt:1e30},toBill:{n:1,amt:NaN},toSend:1,ipPending:1},null,'hello',[]]){
      const o=await runScript(s,{family:'medium',answer:ans});
      assert.ok(o.set&&o.done,'widget still drawn for '+JSON.stringify(ans));
      const t=allText(o);assert.ok(!/<b>|DROP|NaN|undefined|Infinity|e\+/.test(t),'no raw values: '+t);
    }
  }finally{await page.close2();}
});
T('Security: key is not shown in sync logs, not in synced settings, and the widget page has no injected HTML',async()=>{
  const{be,page}=await start();
  try{
    await openWidgetPage(page);await tap(page,'#vc-wg-make');await page.waitForSelector('#vc-wg-script');
    await page.evaluate(()=>{try{syncAll&&syncAll();}catch(e){}});await page.waitForTimeout(1500);await waitIdle(page,60000);
    const sheetDump=JSON.stringify(be.sheets);assert.ok(!sheetDump.includes(KEY),'key not in any sheet');
    // widget calls carry the device token, not the widget key, except the script itself
    assert.ok(be.wg.calls.every(c=>c.t==='tok123'));
    // a key containing HTML from a bad server answer is refused, not shown
    be.wg.keys=['<img src=x onerror=window.__x=1>'];be.wg.on=true;
    await tap(page,'#vc-wg-make');await page.waitForTimeout(800);
    assert.equal(await page.evaluate(()=>window.__x),undefined);
    assert.equal(await page.locator('#vc-wg-page img').count(),0);
    assert.match(await page.locator('#vc-wg-msg').innerText(),/could not|try again/i);
  }finally{await page.close2();}
});
T('Security: config backup / export does not carry the widget key',async()=>{
  const{page}=await start(null,{vc_widget_key:KEY});
  try{
    const src=await page.evaluate(()=>backupConfig.toString());
    assert.ok(!/widget/i.test(src),'backupConfig does not read the widget key');
  }finally{await page.close2();}
});

(async()=>{let pass=0,fail=0;const only=process.argv[2];
  for(const t of tests){if(only&&!t.n.includes(only))continue;try{await t.f();pass++;console.log('PASS',t.n);}catch(e){fail++;console.log('FAIL',t.n,'\n   ',e.message.split('\n').slice(0,6).join('\n    '));}}
  console.log(`\n${pass} passed, ${fail} failed`);process.exit(fail?1:0);})();
