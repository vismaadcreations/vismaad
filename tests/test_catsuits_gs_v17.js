// Code.gs v17: per-suit catalogue counts (3D views and Buy Now taps by suit number) + signed-in catSuits.
const fs=require('fs'),vm=require('vm'),assert=require('assert');
const src=fs.readFileSync(process.env.GS||require('path').join(__dirname,'..','apps-script','Code.gs'),'utf8');
function ctx(o={}){const props={},log=[];let now=Date.parse('2026-12-22T06:00:00Z');const RD=Date;
  class FD extends RD{constructor(...a){if(a.length)super(...a);else super(now);}static now(){return now;}}
  const c={console,Date:FD,_props:props,_log:log,_tick:d=>{now+=d*864e5;},
  Utilities:{formatDate:(d)=>new RD(d.getTime()+330*60000).toISOString().slice(0,10),DigestAlgorithm:{},Charset:{}},Session:{getScriptTimeZone:()=>'Asia/Kolkata'},
  PropertiesService:{getScriptProperties:()=>({getProperty:k=>props[k]===undefined?null:props[k],setProperty:(k,v)=>{if(String(v).length>9000)throw new Error('too big');props[k]=String(v)},deleteProperty:k=>{delete props[k]},getKeys:()=>Object.keys(props)})},
  SpreadsheetApp:{openById:()=>{log.push('sheet');throw new Error('sheet touched')},flush(){}},
  LockService:{getScriptLock:()=>{log.push('scriptlock');return{tryLock:()=>true,releaseLock(){}}},getUserLock:()=>({tryLock:()=>!o.busy,releaseLock(){}})},
  CacheService:{getScriptCache:()=>({get:()=>null,put(){}})},ContentService:{MimeType:{},createTextOutput:t=>({text:t,setMimeType(){return this}})},Logger:{log(){}},MailApp:{}};
  vm.createContext(c);vm.runInContext(src,c);c.deviceAllowed=t=>t==='good';return c}
const get=(c,p)=>JSON.parse(c.doGet({parameter:p}).text);
const hit=(c,k,p)=>get(c,{action:'catHit',k,p});
const suits=c=>get(c,{action:'catSuits',t:'good'});
const tests=[];const T=(n,f)=>tests.push({n,f});

T('a 3D view and a Buy Now tap count for that suit; the day totals still count too',()=>{const c=ctx();hit(c,'view','305');hit(c,'view','305');hit(c,'buy','305');hit(c,'view','288');
  assert.deepEqual(suits(c).suits,{305:[2,1],288:[1,0]});assert.deepEqual(get(c,{action:'catCounts',t:'good'}).days['2026-12-22'],[0,3,1]);});
T('opens never carry a suit; a hit without a suit number still counts the day as before',()=>{const c=ctx();hit(c,'open','305');hit(c,'view');assert.deepEqual(suits(c).suits,{});assert.deepEqual(get(c,{action:'catCounts',t:'good'}).days['2026-12-22'],[1,1,0]);});
T('suit numbers are cleaned: 0305 is 305; anything else is ignored',()=>{const c=ctx();hit(c,'view','0305');for(const p of ['305-1','abc','<img>','123456','-1','1e3','',' 5','__proto__'])hit(c,'view',p);
  assert.deepEqual(suits(c).suits,{305:[1,0]});});
T('counts add up across days and drop off after 62 days',()=>{const c=ctx();hit(c,'buy','301');c._tick(1);hit(c,'buy','301');c._tick(30);hit(c,'view','301');
  assert.deepEqual(suits(c).suits,{301:[1,2]});c._tick(40);hit(c,'view','302');const s=suits(c).suits;assert.deepEqual(s,{301:[1,0],302:[1,0]},JSON.stringify(s));
  assert.ok(Object.keys(c._props).filter(k=>k.startsWith('CATS_')).length<=3,'old days removed');});
T('each day stays under the 9 KB property limit: at most 250 suits a day',()=>{const c=ctx();for(let i=1;i<=400;i++)hit(c,'view',String(i));
  const k=Object.keys(c._props).find(k=>k.startsWith('CATS_'));assert.equal(Object.keys(JSON.parse(c._props[k])).length,250);assert.ok(c._props[k].length<9000);
  hit(c,'view','1');assert.equal(suits(c).suits['1'][0],2,'suits already listed still count');});
T('a suit\'s count stops at 3000 a day',()=>{const c=ctx();const day='CATS_2026-12-22';c._props[day]=JSON.stringify({305:[2999,0]});c._props.CAT_COUNTS=JSON.stringify({'2026-12-22':[0,0,0]});
  for(let i=0;i<5;i++)hit(c,'view','305');assert.equal(JSON.parse(c._props[day])['305'][0],3000);});
T('damaged per-suit storage starts again for that day',()=>{for(const bad of ['{oops','[]','null','"x"']){const c=ctx();c._props['CATS_2026-12-22']=bad;assert.ok(hit(c,'buy','7').ok);assert.deepEqual(suits(c).suits,{7:[0,1]});}});
T('reading needs sign-in; the counter stays public and answers nothing about others',()=>{const c=ctx();hit(c,'view','305');assert.ok(get(c,{action:'catSuits',t:'bad'}).authRequired);
  assert.ok(!/305/.test(c.doGet({parameter:{action:'catSuits'}}).text));assert.ok(!/305/.test(c.doGet({parameter:{action:'catHit',k:'view',p:'306'}}).text));});
T('never touches a sheet or the lock the app saves with',()=>{const c=ctx();hit(c,'view','305');hit(c,'buy','305');assert.ok(!c._log.includes('sheet')&&!c._log.includes('scriptlock'));});
T('a busy moment is skipped without an error and nothing stored',()=>{const c=ctx({busy:true});assert.equal(hit(c,'view','305').ok,false);assert.deepEqual(c._props,{});});
T('other Script Properties are never removed by the clean-up',()=>{const c=ctx();c._props.LINK_SECRET='keep';c._props.BACKUP_STATE='{}';c._props.CAT_COUNTS='{}';hit(c,'view','1');c._tick(70);hit(c,'view','2');
  assert.equal(c._props.LINK_SECRET,'keep');assert.equal(c._props.BACKUP_STATE,'{}');});

let pass=0,fail=0;for(const t of tests){try{t.f();pass++;console.log('PASS',t.n);}catch(e){fail++;console.log('FAIL',t.n,'\n   ',e.message);}}
console.log(`\n${pass} passed, ${fail} failed`);process.exit(fail?1:0);
