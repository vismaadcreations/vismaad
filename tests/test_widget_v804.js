// v15.4.0: widget in the Phulkari look (no top strip), every part sized to the real widget so iOS never squeezes it.
// Carried over from v14.95/v14.98: logo, offline, Lock Screen, old answers, odd numbers, app links.
process.env.TZ='Asia/Kolkata';
// "Needs you" rows that open the right page in the app (#pay, #send, #ip), green tick when nothing is left.
const {makeBackend,openApp,waitIdle}=require('./harness');
const {runScript,allText,textsUnder}=require('./scriptable_fake');
const assert=require('assert');
const KEY='0123456789abcdef0123456789abcdef0123456789abcdef';
const APP='https://vismaadcreations.github.io/vismaad/';
const NOW=Date.parse('2026-12-16T12:33:00Z'); // 6:03 pm in India
const DAYS=[1000,2000,0,4000,1500,3000,2344.92].map((amt,i)=>({d:'2026-12-'+(10+i),amt}));
const FULL={ok:true,date:'2026-12-16',at:'2026-12-16T12:33:00.000Z',sales:{n:1,amt:2344.92},toBill:{n:1,amt:1099.97},toSend:5,ipPending:1,
  yday:{n:2,amt:3000},days:DAYS,month:{n:23,amt:48250},prevMonth:{n:20,amt:43080},waiting:{n:2,oldestDays:2},ipUpdated:'2026-12-13T10:00:00Z'};
const tests=[];const T=(n,f)=>tests.push({n,f});
let SCRIPT='';
async function script(){
  if(SCRIPT)return SCRIPT;
  const be=makeBackend();const page=await openApp(be,{});
  try{await page.waitForTimeout(800);SCRIPT=await page.evaluate(k=>vcWgScript(k),KEY);}finally{await page.close2();}
  return SCRIPT;
}
const run=(fam,ans,extra)=>script().then(s=>runScript(s,Object.assign({family:fam,answer:ans,now:NOW},extra||{})));
const stackWith=(o,re)=>o.stacks.find(st=>st.url&&textsUnder(st).some(t=>re.test(t)));

// ── unit: the Phulkari look ──
const {renderWidget}=require('./scriptable_render');
const MAROON=/4B1429|F6E9DA/i,GOLD=/A8792B|D9B56A/i,GREEN=/2E7D4F|7CD39C/i;
const colorsOf=o=>JSON.stringify([o.widget.backgroundColor,o.widget.backgroundGradient,o.stacks.map(x=>x.backgroundColor),o.texts.map(x=>x.textColor),o.drawn.map(d=>d.ops.filter(x=>x[0]!=='path'))]);
T('Look: ivory gradient (dark: deep plum), maroon serif amount, smaller paise, gold trend',async()=>{
  const o=await run('medium',Object.assign({},FULL,{sales:{n:1,amt:3600.5}}));
  const g=JSON.stringify(o.widget.backgroundGradient);assert.ok(/FFFBF4/i.test(g)&&/F6EADB/i.test(g)&&/2A0F1E/i.test(g),'ivory to sand, plum in dark: '+g);
  const hero=o.texts.find(x=>x.text==='₹3,600');assert.ok(hero&&hero.font.name==='Didot'&&MAROON.test(JSON.stringify(hero.textColor)),'maroon Didot amount');
  const paise=o.texts.find(x=>x.text==='.50');assert.ok(paise&&paise.font.n<hero.font.n,'paise smaller');
  const tr=o.texts.find(x=>/on yesterday/.test(x.text));assert.ok(GOLD.test(JSON.stringify(tr.textColor)),'trend in gold');
});
T('No top phulkari strip, no Rose ivory leftovers, no coloured boxes',async()=>{
  for(const fam of ['small','medium','large']){
    const o=await run(fam,FULL);const c=colorsOf(o);
    assert.ok(!/C2185B|F2A900|E0592A/i.test(c),fam+': no stitch strip colours');
    assert.ok(!/B76E79|E3A1AB|F7EFF0/i.test(c),fam+': no Rose ivory colours');
    assert.ok(!o.stacks.some(x=>x.cornerRadius>0&&x.backgroundColor),fam+': no pill boxes');
  }
});
T('Nothing shrinks: amounts and labels never shrink below 80%',async()=>{
  for(const fam of ['small','medium','large']){const o=await run(fam,FULL);o.texts.forEach(x=>assert.ok(x.minimumScaleFactor>=0.8,fam+' '+x.text+' '+x.minimumScaleFactor));}
});
const SCREENS=['320x568','375x667','375x812','393x852','402x874','414x896','430x932','440x956'];
T('Fits every iPhone: small, medium and large drawn at real widget sizes stay inside the widget',async()=>{
  const s=await script();
  for(const scr of SCREENS)for(const fam of ['small','medium','large'])for(const ans of [FULL,Object.assign({},FULL,{sales:{n:12,amt:123456.78},toBill:{n:15,amt:99999.99},toSend:88,ipPending:99,waiting:{n:10,oldestDays:45},month:{n:300,amt:1234567}})]){
    const r=await renderWidget(s,{family:fam,screen:scr,answer:ans,now:NOW});
    assert.deepEqual(r.overflow,[],fam+' '+scr+' sticks out: '+r.overflow.join('; '));
    assert.ok(r.used<=r.avail,fam+' '+scr+' too tall: '+r.used+' of '+r.avail);
  }
});
T('Fits: both sides have the same margin on your iPhone 16 Pro (large)',async()=>{
  const s=await script();const r=await renderWidget(s,{family:'large',screen:'402x874',answer:FULL,now:NOW});
  assert.deepEqual(r.overflow,[]);assert.equal(r.width,314);
});
T('Large: name, time, today, December total vs last month, 7-day line, Needs you with details',async()=>{
  const o=await run('large',FULL);const t=allText(o);
  assert.match(t,/VISMAAD CREATIONS/);assert.match(t,/6:03 pm/);assert.match(t,/TODAY · 1 BILL/);assert.match(t,/NEEDS YOU/);
  assert.match(t,/DECEMBER/);assert.match(t,/₹48,250/);assert.match(t,/↑ 12% on last month/);
  ['To bill','Waiting for bank','To send','India Post'].forEach(l=>assert.ok(t.includes(l),l));
  assert.match(t,/₹1,099\.97 received/);assert.match(t,/oldest 2 days/);assert.match(t,/no tracking yet/);assert.match(t,/updated 3 days ago/);
  assert.ok(!/December so far/.test(t),'no repeated month line');
});
T('7-day line: one dot per day, each day letter centred under its own dot, today last',async()=>{
  const o=await run('large',FULL);
  const dc=o.drawn.find(d=>d.ops.filter(x=>x[0]==='ellipse').length===7);assert.ok(dc,'7 dots');
  const dots=dc.ops.filter(x=>x[0]==='ellipse').map(x=>x[1].x+x[1].w/2);
  const letters=dc.ops.filter(x=>x[0]==='text');assert.equal(letters.length,7);
  letters.forEach((x,i)=>assert.ok(Math.abs(x[2].x+x[2].w/2-dots[i])<0.01,'letter '+i+' under its dot'));
  assert.equal(letters[6][1],'W','16 Dec 2026 is a Wednesday');
  assert.ok(dc.size.w>=300&&dc.size.w<=316,'as wide as the widget: '+dc.size.w);
});
T('7-day line: a week of zeros draws a flat line without odd numbers',async()=>{
  const o=await run('large',Object.assign({},FULL,{days:DAYS.map(d=>({d:d.d,amt:0})),sales:{n:0,amt:0}}));
  const dc=o.drawn.find(d=>d.ops.filter(x=>x[0]==='ellipse').length===7);
  dc.ops.filter(x=>x[0]==='ellipse').forEach(x=>assert.ok(isFinite(x[1].y),'finite'));
});
T('Medium: today, amount, trend, 7-day line, Needs you list with four counts',async()=>{
  const o=await run('medium',Object.assign({},FULL,{sales:{n:1,amt:3600},yday:{n:2,amt:3000}}));const t=allText(o);
  assert.match(t,/TODAY · 1 BILL/);assert.match(t,/₹3,600/);assert.match(t,/↑ 20% on yesterday/);assert.match(t,/LAST 7 DAYS/);assert.match(t,/NEEDS YOU/);
  ['To bill','Waiting for bank','To send','India Post'].forEach(l=>assert.ok(o.texts.some(x=>x.text===l),l));
  assert.ok(o.drawn.some(d=>d.ops.filter(x=>x[0]==='ellipse').length===7),'line drawn');
});
T('Small: logo, TODAY, whole rupees, trend, to bill / to send / at bank',async()=>{
  const o=await run('small',Object.assign({},FULL,{sales:{n:1,amt:3600}}));const t=allText(o);
  assert.match(t,/TODAY/);assert.match(t,/₹3,600\b/);assert.ok(!/\.00/.test(t));assert.match(t,/↑ 20% on yesterday/);
  ['to bill','to send','at bank'].forEach(l=>assert.ok(o.texts.some(x=>x.text===l),l));
  assert.ok(o.images.some(i=>i.image&&i.image.kind==='img'),'logo shown');
  assert.ok(o.requests.some(u=>u===APP+'icon-192.png'),'logo from the app site');
});
T('Counts: nothing left = green tick; something left = maroon serif number',async()=>{
  const o=await run('large',Object.assign({},FULL,{toBill:{n:0,amt:0},waiting:{n:0,oldestDays:0},toSend:0,ipPending:3}));
  const tick=o.texts.find(x=>x.text==='✓');assert.ok(tick&&GREEN.test(JSON.stringify(tick.textColor)),'green tick');
  const three=o.texts.find(x=>x.text==='3');assert.ok(three&&MAROON.test(JSON.stringify(three.textColor))&&three.font.name==='Didot','maroon count');
});
T('Tap: each row and count opens its page; the rest opens the app',async()=>{
  for(const fam of ['medium','large']){
    const o=await run(fam,FULL);
    const by=re=>o.stacks.find(st=>st.url&&textsUnder(st).some(x=>re.test(x)));
    assert.equal(by(/^To bill$/).url,APP+'#pay',fam+' to bill');assert.equal(by(/^Waiting for bank$/).url,APP+'#pay',fam+' waiting');
    assert.equal(by(/^To send$/).url,APP+'#send',fam+' to send');assert.equal(by(/^India Post$/).url,APP+'#ip',fam+' india post');
    assert.equal(o.widget.url,APP);
  }
  const s=await run('small',FULL);const by=re=>s.stacks.find(st=>st.url&&textsUnder(st).some(x=>re.test(x)));
  assert.equal(by(/^to bill$/).url,APP+'#pay');assert.equal(by(/^to send$/).url,APP+'#send');assert.equal(s.widget.url,APP);
});
T('Unknown newer iPhone: size worked out from the screen, a little smaller to be safe',async()=>{
  const s=await script();const r=await renderWidget(s,{family:'large',screen:'440x956',answer:FULL,now:NOW});assert.deepEqual(r.overflow,[]);
  const o=await run('large',FULL,{screen:{width:440,height:956}});
  const dc=o.drawn.find(d=>d.ops.filter(x=>x[0]==='ellipse').length===7);assert.ok(dc.size.w>300&&dc.size.w<345,'chart width '+dc.size.w);
});
T('Logo: saved after the first load, used offline; a failed logo never breaks the widget',async()=>{
  const a=await run('small',FULL);
  const b=await run('small',FULL,{logoFails:true,cache:a.files});assert.ok(b.set&&b.images.some(i=>i.image&&i.image.kind==='img'),'saved logo used');
  const c=await run('small',FULL,{logoFails:true});assert.ok(c.set&&c.done,'still drawn');
});
T('Offline: last numbers with the time in amber; key off says make a new key',async()=>{
  const a=await run('medium',FULL);
  const off=await run('medium',FULL,{throwNet:true,cache:a.files});assert.match(allText(off),/Offline · 6:03 pm/);assert.match(allText(off),/₹2,344/);
  const k=allText(await run('medium',{error:'Not allowed'},{cache:a.files}));assert.match(k,/new key/i);assert.ok(!/2,344/.test(k));
});
T('Lock Screen: rectangular has today with trend and the counts; inline and circular fit',async()=>{
  const r=allText(await run('accessoryRectangular',Object.assign({},FULL,{sales:{n:1,amt:3600}})));
  assert.match(r,/₹3,600 today ↑20%/);assert.match(r,/1 to bill · 5 to send/);assert.match(r,/2 waiting for bank/);
  const i=await run('accessoryInline',FULL);assert.equal(i.texts.length,1);assert.ok(i.texts[0].text.length<=40,'inline short: '+i.texts[0].text);
  const c=await run('accessoryCircular',FULL);assert.ok(c.set);
});
T('Old server answer (before v11, no new numbers) still draws every size without odd text',async()=>{
  const old={ok:true,date:'2026-12-16',at:'2026-12-16T12:33:00.000Z',sales:{n:1,amt:2344.92},toBill:{n:1,amt:1099.97},toSend:5,ipPending:1};
  for(const fam of ['small','medium','large','accessoryRectangular','accessoryInline','accessoryCircular']){
    const o=await run(fam,old);assert.ok(o.set&&o.done,fam);
    assert.ok(!/NaN|undefined|null|Infinity/.test(allText(o)),fam+': '+allText(o));
  }
});
T('Security: odd new numbers (text, negative, huge, wrong shapes) never show raw values',async()=>{
  const bad=Object.assign({},FULL,{yday:'x',days:[{d:'<b>',amt:'1e400'},null,5,{amt:-3}],month:{amt:'abc'},prevMonth:{amt:1e30},waiting:{n:'9; DROP',oldestDays:-5},ipUpdated:'<script>'});
  for(const fam of ['small','medium','large','accessoryRectangular']){
    const o=await run(fam,bad);assert.ok(o.set&&o.done,fam);
    const t=allText(o);assert.ok(!/<b>|<script>|DROP|NaN|undefined|Infinity|e\+/.test(t),fam+': '+t);
  }
});

// ── integration: the app opens the page from the widget link ──
for(const [label,vp] of [['phone',{width:390,height:844}],['computer',{width:1280,height:800}]]){
  T('Links ('+label+'): #pay opens Payments, #ip opens Tracking, #send shows Pending Orders; the link is then cleared',async()=>{
    const be=makeBackend();const page=await openApp(be,{});
    try{
      await page.setViewportSize(vp);await page.waitForTimeout(1200);await waitIdle(page,60000);
      await page.evaluate(()=>{location.hash='#pay';});await page.waitForTimeout(900);
      assert.equal(await page.evaluate(()=>document.getElementById('sub-page-container').style.display),'flex');
      assert.match(await page.locator('#sub-page-title').innerText(),/Payments/);
      assert.equal(await page.evaluate(()=>location.hash),'');
      await page.evaluate(()=>{location.hash='#ip';});await page.waitForTimeout(900);
      assert.match(await page.locator('#sub-page-title').innerText(),/Tracking/);
      await page.evaluate(()=>{location.hash='#send';});await page.waitForTimeout(900);
      assert.notEqual(await page.evaluate(()=>document.getElementById('sub-page-container').style.display),'flex','sub page closed');
      assert.ok(await page.locator('#dash-orders').isVisible(),'Pending Orders on screen');
      const box=await page.locator('#dash-orders').boundingBox();assert.ok(box.y<vp.height,'scrolled into view');
      await page.evaluate(()=>{location.hash='#nonsense<img src=x onerror=window.__x=1>';});await page.waitForTimeout(500);
      assert.equal(await page.evaluate(()=>window.__x),undefined);
      assert.deepEqual(page.errors,[]);
    }finally{await page.close2();}
  });
}
T('Links: opening the app straight at #pay (as Safari does from the widget) shows Payments',async()=>{
  const be=makeBackend();const page=await openApp(be,{});
  try{
    await page.waitForTimeout(800);const u=page.url().split('#')[0];
    await page.goto(u+'#pay');await page.waitForTimeout(2500);
    assert.match(await page.locator('#sub-page-title').innerText(),/Payments/);
  }finally{await page.close2();}
});
T('Widget page explains the new look in words',async()=>{
  const be=makeBackend();const bg=be.handleGet;be.handleGet=u=>{const p=Object.fromEntries(new URL(u).searchParams);if(p.action==='widgetStatus')return{status:200,body:p.callback+'({"ok":true,"on":false})'};return bg(u);};
  const page=await openApp(be,{});
  try{await page.waitForTimeout(800);await page.evaluate(()=>showSubPage('widget'));await page.waitForTimeout(600);
    const t=await page.locator('#vc-wg-page').innerText();assert.match(t,/yesterday/i);assert.match(t,/waiting for the bank/i);assert.match(t,/opens that page/i);
  }finally{await page.close2();}
});

(async()=>{let pass=0,fail=0;const only=process.argv[2];
  for(const t of tests){if(only&&!t.n.includes(only))continue;try{await t.f();pass++;console.log('PASS',t.n);}catch(e){fail++;console.log('FAIL',t.n,'\n   ',e.message.split('\n').slice(0,6).join('\n    '));}}
  console.log(`\n${pass} passed, ${fail} failed`);process.exit(fail?1:0);})();
