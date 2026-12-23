// Code.gs v12: public catalogue counter. Runs the whole Code.gs with fake Google services.
const fs=require('fs'),vm=require('vm'),assert=require('assert');
const src=fs.readFileSync(process.env.GS||require('path').join(__dirname,'..','apps-script','Code.gs'),'utf8');
function ctx(o={}){const props={},log=[];const c={console,_props:props,_log:log,
  Utilities:{formatDate:()=>c._today,DigestAlgorithm:{},Charset:{}},Session:{getScriptTimeZone:()=>'Asia/Kolkata'},
  PropertiesService:{getScriptProperties:()=>({getProperty:k=>props[k]===undefined?null:props[k],setProperty:(k,v)=>{props[k]=String(v)},deleteProperty:k=>{delete props[k]}})},
  SpreadsheetApp:{openById:()=>{log.push('sheet');throw new Error('sheet touched')},flush(){}},
  LockService:{getScriptLock:()=>{log.push('scriptlock');return{tryLock:()=>true,releaseLock(){}}},getUserLock:()=>({tryLock:()=>!o.busy,releaseLock(){log.push('free')}})},
  CacheService:{getScriptCache:()=>({get:()=>null,put(){}})},ContentService:{MimeType:{},createTextOutput:t=>({text:t,setMimeType(){return this}})},Logger:{log(){}},MailApp:{}};
  c._today='2026-12-22';vm.createContext(c);vm.runInContext(src,c);c.deviceAllowed=t=>t==='good';return c}
const get=(c,p)=>JSON.parse(c.doGet({parameter:p}).text);
let n=0;const T=(name,f)=>{f();n++;console.log('PASS',name)};
T('counts each kind and reads back when signed in',()=>{const c=ctx();get(c,{action:'catHit',k:'open'});get(c,{action:'catHit',k:'open'});get(c,{action:'catHit',k:'view'});get(c,{action:'catHit',k:'buy'});assert.deepEqual(get(c,{action:'catCounts',t:'good'}).days,{'2026-12-22':[2,1,1]})});
T('reading needs sign-in',()=>{const c=ctx();assert(get(c,{action:'catCounts',t:'bad'}).authRequired);assert(!/days/.test(c.doGet({parameter:{action:'catCounts'}}).text))});
T('unknown or hostile kinds are refused and nothing is stored',()=>{const c=ctx();for(const k of[undefined,'','__proto__','constructor','OPEN','<script>',{}])assert(get(c,{action:'catHit',k}).error);assert.deepEqual(c._props,{})});
T('stops at the daily limit',()=>{const c=ctx();c._props.CAT_COUNTS=JSON.stringify({'2026-12-22':[2999,0,0]});for(let i=0;i<5;i++)get(c,{action:'catHit',k:'open'});assert.equal(JSON.parse(c._props.CAT_COUNTS)['2026-12-22'][0],3000)});
T('keeps 62 days and stays small',()=>{const c=ctx();for(let i=0;i<100;i++){c._today=new Date(Date.UTC(2026,0,1+i)).toISOString().slice(0,10);get(c,{action:'catHit',k:'open'})}const d=JSON.parse(c._props.CAT_COUNTS);assert.equal(Object.keys(d).length,62);assert(d['2026-04-10']);assert(c._props.CAT_COUNTS.length<9000)});
T('damaged storage starts again',()=>{for(const bad of['{oops','[]','null','{"2026-12-22":"x"}']){const c=ctx();c._props.CAT_COUNTS=bad;assert(get(c,{action:'catHit',k:'buy'}).ok);assert.equal(get(c,{action:'catCounts',t:'good'}).days['2026-12-22'][2],1)}});
T('never touches a sheet or the lock the app saves with',()=>{const c=ctx();get(c,{action:'catHit',k:'open'});assert(!c._log.includes('sheet')&&!c._log.includes('scriptlock'))});
T('a busy moment is skipped without an error',()=>{const c=ctx({busy:true});assert.equal(get(c,{action:'catHit',k:'open'}).ok,false);assert.deepEqual(c._props,{})});
console.log(n+' passed');
