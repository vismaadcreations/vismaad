// v15.15.0: "Say the bill" for walk-in bills (vcVbParse / vcVbFill). Phone keyboard dictation everywhere; own mic button where the browser allows it.
const {makeBackend,openApp,waitIdle}=require('./harness');const assert=require('assert');
const PH={width:390,height:844},SM={width:360,height:600},LP={width:1366,height:720};
const tests=[];const T=(n,f)=>tests.push({n,f});
const V=(id,label,qty)=>({id,label,qty,photos:[]});
const P=(no,name,sell,qty,vars)=>({prodNo:no,name,fabric:'Silk',sellPrice:sell,cost:Math.round(sell*0.6),qty,qtyOriginal:qty,dateAdded:'2026-11-01',variants:vars||[],updatedAt:'2026-12-01T00:00:00Z'});
const STK=[P(145,'Organza Print',1850,3,[V('v145r','Red',1),V('v145g','Bottle Green',2)]),P(146,'Banarasi Brocade',2450,1),P(147,'Cotton Daily',950,4),P(148,'Gone Suit',1200,0),P(12,'Tiny Number',700,2)];
async function start(vp=PH,o={}){const be=makeBackend();be.sheets.Inventory=STK.map(p=>Object.assign({},p,{variants:JSON.stringify(p.variants)}));
  const page=await openApp(be,{vc_stk:STK},o.hooks||{});if(o.ua)await page.context().setExtraHTTPHeaders({});
  await page.setViewportSize(vp);await page.waitForTimeout(1200);await waitIdle(page,60000);
  await page.evaluate(()=>showPage('invoice',document.getElementById('bnav-invoice')||null));await page.waitForTimeout(300);return page}
const with_=(n,vp,o,f)=>T(n,async()=>{const p=await start(vp,o);try{await f(p);assert.deepEqual(p.errors,[])}finally{await p.close2()}});
const parse=(p,t)=>p.evaluate(t=>vcVbParse(t,inventory),t);
const its=r=>r.items.map(i=>[i.prodNo,i.qty,i.price==null?null:i.price,i.variantLabel||null]);
const say=async(p,t)=>{await p.fill('#vc-vb-text',t);await p.click('#vc-vb-go');await p.waitForTimeout(250)};
const rows=p=>p.evaluate(()=>items.filter(i=>i.prodNo).map(i=>({no:i.prodNo,qty:i.qty,unit:i.unitPrice,after:i.afterPrice===''||i.afterPrice==null?null:Number(i.afterPrice),v:i.variantLabel||null})));
const fits=p=>p.evaluate(()=>[...document.querySelectorAll('#vc-vb, #vc-vb *')].every(e=>e.getBoundingClientRect().right<=innerWidth+1));

// ── unit: understanding what was said ──
with_('"145 and 146, cash 2400": two suits, cash ₹2,400',PH,{},async p=>{const r=await parse(p,'145 and 146, cash 2400');assert.deepEqual(its(r),[[145,1,null,null],[146,1,null,null]]);assert.equal(r.cash,2400);assert.equal(r.upi,false)});
with_('"145 red 1850 UPI": colour, price, UPI',PH,{},async p=>{const r=await parse(p,'145 red 1850 UPI');assert.deepEqual(its(r),[[145,1,1850,'Red']]);assert.equal(r.upi,true);assert.equal(r.cash,null)});
with_('dictation style: "#145, 146 & 147. Cash." and "aur"',PH,{},async p=>{let r=await parse(p,'#145, 146 & 147. Cash.');assert.deepEqual(its(r).map(x=>x[0]),[145,146,147]);assert.equal(r.cash,'all');
  r=await parse(p,'145 aur 147 cash');assert.deepEqual(its(r).map(x=>x[0]),[145,147])});
with_('quantity: "145 x2", "2 pieces of 147", "147 two pieces"',PH,{},async p=>{assert.deepEqual(its(await parse(p,'145 x2 cash')),[[145,2,null,null]]);assert.deepEqual(its(await parse(p,'2 pieces of 147')),[[147,2,null,null]]);assert.deepEqual(its(await parse(p,'147 two pieces')),[[147,2,null,null]])});
with_('prices: "₹1,850", "Rs 1850", "1850 rupees", "for 1850"',PH,{},async p=>{for(const t of['145 ₹1,850','145 Rs 1850','145 1850 rupees','145 for 1850','145 at 1850/-'])assert.deepEqual(its(await parse(p,t)),[[145,1,1850,null]],t)});
with_('amount before the word: "2400 cash"; split "cash 1000 rest UPI"',PH,{},async p=>{let r=await parse(p,'145, 146 2400 cash');assert.equal(r.cash,2400);assert.deepEqual(its(r).map(x=>x[0]),[145,146]);
  r=await parse(p,'145 cash 1000 rest UPI');assert.equal(r.cash,1000);assert.equal(r.upi,true)});
with_('colour: two-word colour, and a colour this suit does not have is reported',PH,{},async p=>{assert.deepEqual(its(await parse(p,'145 bottle green')),[[145,1,null,'Bottle Green']]);
  const r=await parse(p,'145 blue');assert.deepEqual(its(r),[[145,1,null,null]]);assert.ok(r.notes.some(n=>/blue/i.test(n)),r.notes)});
with_('a suit number not in stock list is reported, not added; a sold-out suit is added with a warning',PH,{},async p=>{const r=await parse(p,'999 and 148');assert.deepEqual(its(r).map(x=>x[0]),[148]);
  assert.ok(r.notes.some(n=>/999/.test(n)&&/not found/i.test(n)),r.notes);assert.ok(r.notes.some(n=>/148/.test(n)&&/sold out/i.test(n)),r.notes)});
with_('a small suit number still counts as a suit; a price is never taken as a suit',PH,{},async p=>{assert.deepEqual(its(await parse(p,'12 and 145 1850')),[[12,1,null,null],[145,1,1850,null]]);assert.deepEqual(its(await parse(p,'146 for 145')),[[146,1,145,null]])});
with_('mobile number: "phone 98765 43210"',PH,{},async p=>{const r=await parse(p,'145 cash phone 98765 43210');assert.equal(r.phone,'9876543210');assert.deepEqual(its(r).map(x=>x[0]),[145])});
with_('nothing useful, empty, or junk: no crash, nothing added',PH,{},async p=>{for(const t of['','   ','hello there','<img src=x onerror=alert(1)>',null,'9'.repeat(4000),'cash cash upi'])
  {const r=await p.evaluate(t=>vcVbParse(t,inventory),t);assert.equal(r.items.length,0,String(t).slice(0,20))}});
with_('very long text is cut, at most 20 suits',PH,{},async p=>{const r=await parse(p,Array(60).fill('147').join(' and '));assert.ok(r.items.length<=20)});

// ── integration: the bill page ──
with_('Walk-in bill shows "Say the bill"; Online hides it',PH,{},async p=>{assert.ok(await p.isVisible('#vc-vb'));await p.evaluate(()=>vcFormMode('online'));assert.ok(!await p.isVisible('#vc-vb'));await p.evaluate(()=>vcFormMode('walk'));assert.ok(await p.isVisible('#vc-vb'))});
with_('fills the bill: suits, list prices, cash box; shows what it understood',PH,{},async p=>{await say(p,'145 and 146, cash 2400');
  assert.deepEqual(await rows(p),[{no:145,qty:1,unit:1850,after:null,v:null},{no:146,qty:1,unit:2450,after:null,v:null}]);
  assert.equal(await p.inputValue('#vc-pay-cash'),'2400');assert.equal(await p.evaluate(()=>_vcPayCash),2400);
  const t=await p.innerText('#vc-vb-out');assert.match(t,/#145/);assert.match(t,/#146/);assert.match(t,/Cash ₹2,400/);assert.match(t,/bill is ₹4,300/i)});
with_('a lower spoken price goes in "Price after discount"; colour is chosen',PH,{},async p=>{await say(p,'145 red 1700 upi');assert.deepEqual(await rows(p),[{no:145,qty:1,unit:1850,after:1700,v:'Red'}]);
  assert.equal(await p.evaluate(()=>_vcPayCash),0);assert.match(await p.innerText('#vc-vb-out'),/UPI/)});
with_('"cash" alone: the cash box gets the bill total',PH,{},async p=>{await say(p,'147 x2 cash');assert.deepEqual(await rows(p),[{no:147,qty:2,unit:950,after:null,v:null}]);assert.equal(await p.evaluate(()=>_vcPayCash),1900)});
with_('a suit already on the bill stays; the empty row is used first',PH,{},async p=>{await say(p,'146');await say(p,'147');assert.deepEqual((await rows(p)).map(r=>r.no),[146,147]);assert.equal(await p.evaluate(()=>items.length),2)});
with_('unknown suit and sold-out suit are shown in the note',PH,{},async p=>{await say(p,'999 and 148');const t=await p.innerText('#vc-vb-out');assert.match(t,/999/);assert.match(t,/not found/i);assert.match(t,/sold out/i)});
with_('what was said is shown as text, never run',PH,{},async p=>{await say(p,'<img src=x onerror="window.__v=1"> 145');assert.equal(await p.evaluate(()=>window.__v),undefined);assert.equal(await p.locator('#vc-vb img').count(),0)});
with_('the phone number goes into Phone',PH,{},async p=>{await say(p,'145 cash phone 98765 43210');assert.equal((await p.inputValue('#c-phone')).replace(/\D/g,''),'9876543210')});
// mic: own button only where the browser has speech; never on iPhone
with_('no speech in the browser: no mic button, a hint to use the keyboard mic',PH,{},async p=>{await p.evaluate(()=>{window.webkitSpeechRecognition=undefined;window.SpeechRecognition=undefined;vcVbSetup()});assert.ok(!await p.isVisible('#vc-vb-mic'));assert.match(await p.innerText('#vc-vb'),/keyboard/i)});
const fakeSR=()=>{window.webkitSpeechRecognition=function(){const r=this;r.start=()=>{window.__srStarted=(window.__srStarted||0)+1;setTimeout(()=>{r.onresult&&r.onresult({results:[[{transcript:window.__srSay||'146 cash'}]]});r.onend&&r.onend()},50)};r.stop=()=>{};r.abort=()=>{};};window.SpeechRecognition=window.webkitSpeechRecognition};
with_('Android/laptop with speech: tap the mic, speak, the bill fills',PH,{hooks:{__testHooks:undefined}},async p=>{await p.evaluate(fakeSR);await p.evaluate(()=>vcVbSetup());assert.ok(await p.isVisible('#vc-vb-mic'));
  await p.click('#vc-vb-mic');await p.waitForFunction(()=>items.some(i=>i.prodNo===146),null,{timeout:5000});assert.equal(await p.inputValue('#vc-vb-text'),'146 cash');assert.equal(await p.evaluate(()=>_vcPayCash),2450)});
with_('iPhone: never shows the mic button even if the browser claims speech',PH,{},async p=>{await p.evaluate(fakeSR);await p.evaluate(()=>{Object.defineProperty(navigator,'userAgent',{get:()=>'Mozilla/5.0 (iPhone; CPU iPhone OS 18_0 like Mac OS X) AppleWebKit/605.1.15 Mobile/15E148'});vcVbSetup()});
  assert.ok(!await p.isVisible('#vc-vb-mic'));assert.match(await p.innerText('#vc-vb'),/keyboard/i)});
with_('mic refused or failed: a plain message, no crash',PH,{},async p=>{await p.evaluate(()=>{window.webkitSpeechRecognition=function(){const r=this;r.start=()=>setTimeout(()=>{r.onerror&&r.onerror({error:'not-allowed'});r.onend&&r.onend()},30);r.stop=()=>{};r.abort=()=>{};};window.SpeechRecognition=window.webkitSpeechRecognition;vcVbSetup()});
  await p.click('#vc-vb-mic');await p.waitForTimeout(300);assert.match(await p.innerText('#vc-vb-out'),/microphone/i)});
for(const [nm,vp] of [['small phone',SM],['laptop',LP]])with_('fits a '+nm,vp,{},async p=>{await say(p,'145 red 1700 and 146 cash 2400');assert.ok(await fits(p))});

(async()=>{const only=process.env.ONLY;let pass=0,fail=0;for(const t of tests){if(only&&!t.n.includes(only))continue;try{await t.f();pass++;console.log('PASS',t.n)}catch(e){fail++;console.log('FAIL',t.n,'\n   ',String(e.message).split('\n').slice(0,4).join('\n    '))}}
  console.log(`\n${pass} passed, ${fail} failed`);process.exit(fail?1:0)})();
