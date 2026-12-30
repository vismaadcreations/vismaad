// Runs test files side by side. Each file is its own process with its own browser, web address and made-up sheet, so files share nothing.
//   node tests/run.js                    the complete run
//   node tests/run.js --small sales home the tests of those pages plus the main ones (bills, payments, stock, sync). For a change to how
//                                        a page looks or filters. Refuses when the change seems to touch money, GST, stock or sync.
//   node tests/run.js --only ds_ sync    files whose name contains one of these words (while working on something)
//   node tests/run.js --day              the end-of-day run: complete, but only if something went live since yesterday without one
//   -j 2  two at a time (1 = one after another)
// Exit code 0 only if every file passed. A failure is never tried again here: a rerun would hide a real fault.
const {spawn,execFileSync}=require('child_process'),fs=require('fs'),path=require('path'),os=require('os');
const G=require('./groups'),ROOT=path.join(__dirname,'..');
const git=(...a)=>execFileSync('git',a,{cwd:ROOT,encoding:'utf8',maxBuffer:1e9}).trim();
const nameOf=f=>f.replace(/^test_/,'').replace(/(_v\d+)?\.js$/,'');
const words=s=>s.split(/\s+/).filter(Boolean);

// ── what to run ──
const all=fs.readdirSync(__dirname).filter(f=>/^test_.*\.js$/.test(f)).sort();
function listFor(pages){const want=new Set([G.main,...pages.map(p=>G.pages[p])].flatMap(words));return all.filter(f=>want.has(nameOf(f)));}
function listErrors(){
  const known=new Set([G.main,...Object.values(G.pages)].flatMap(words)),have=new Set(all.map(nameOf));
  return [...all.filter(f=>!known.has(nameOf(f))).map(f=>f+' is in no list of tests/groups.js'),...[...known].filter(n=>!have.has(n)).map(n=>'tests/groups.js names "'+n+'" but there is no such test file')];
}
// Words that mean a changed line may touch money, GST, stock or sync. Better one complete run too many than one too few.
const DEEP=/\b(save\w*|gs[A-Z]\w*|sync\w*|_iv\w*|_qs\w*|lsSet|flatten\w*|localStorage|SHEETS|VCX|updatedAt|invUpdatedAt|qtySold|qty|stock\w*|linkedInvoices|grandTotal|taxable\w*|gst\w*|cgst|sgst|igst|hsn|discount|shippingCost|shipping|costPrice|unitPrice|sellPrice|payClaims|payRecs|payCash|payUpi|dsPaid\w*|dsShipPaid\w*|invoiceStatus|recalc\w*|creditNotes|deleted\w*)\b/i;
// diff: text of `git diff -U0`. Gives the reasons why a small run is not enough.
function deepReasons(diff){
  const out=[];let file='',spec=false;
  for(const l of diff.split('\n')){
    if(l.startsWith('diff --git')){file='';spec=false;continue;}
    if(l.startsWith('+++ ')||l.startsWith('--- ')){const f=l.slice(4).replace(/^[ab]\//,'');if(f!=='/dev/null')file=f;
      if(/^apps-script\//.test(file)&&!out.includes(file+' (the Sheet side) changed'))out.push(file+' (the Sheet side) changed');
      if(/^tests\/(harness|run|groups)\.js$/.test(file)&&!out.includes(file+' (used by all tests) changed'))out.push(file+' (used by all tests) changed');continue;}
    if(!/^[+-]/.test(l)||!/\.(html|js)$/.test(file)||/^tests\//.test(file))continue;
    const t=l.slice(1).trim();if(!t||t.startsWith('//')||/^(APP:|LAST_CHANGE:|PREV_CHANGE:|TESTS:|\([A-Z]{1,3}\d+\) )/.test(t))continue; // notes, not code
    const m=t.match(DEEP);if(m)out.push(file+': "'+m[0]+'" in: '+t.slice(0,90));
  }
  return out;
}
// ── the end of the day ──
// log: commits that changed the app, newest first, [{h, msg}]. The run is needed unless the newest one had a complete run.
const dayNeeds=log=>!!log.length&&!/^Tests: complete\b/im.test(log[0].msg);
function dayLog(){
  git('fetch','-q','origin','main');
  const base=git('rev-list','-1','--first-parent','--before=25 hours ago','origin/main'),SEP='\x01',END='\x02';
  return git('log','--no-merges','--topo-order','--format=%h'+SEP+'%B'+END,(base?base+'..':'')+'origin/main','--','.',':(exclude)assets/products').split(END).map(x=>x.trim()).filter(Boolean).map(x=>{const [h,msg]=x.split(SEP);return{h,msg};});
}
module.exports={listFor,listErrors,deepReasons,dayNeeds,nameOf,all};
if(require.main!==module)return;

const argv=process.argv.slice(2),rest=[];let mode='all',jobs=2*Math.max(1,os.cpus().length),limit=12*60e3,force=false;
const MODES={'--small':'small','--only':'only','--day':'day'};
for(let i=0;i<argv.length;i++){const a=argv[i];if(a==='-j')jobs=Math.max(1,parseInt(argv[++i])||1);else if(a==='--limit')limit=Number(argv[++i])*1000;else if(a==='--looks-only')force=true;else if(MODES[a])mode=MODES[a];else rest.push(a);}
const stop=(m,c)=>{console.log(m);process.exit(c);};
if(mode==='all'&&rest.length)stop('Say --small <page> or --only <word>. Pages: '+Object.keys(G.pages).join(' '),2);
const wrong=listErrors();if(wrong.length)stop('NOT STARTED. '+wrong.join('\n'),2);
let files=all;
if(mode==='only'){files=all.filter(f=>rest.some(w=>f.includes(w)));if(!files.length)stop('No test file matches: '+rest.join(' '),2);}
if(mode==='small'){
  const odd=rest.filter(p=>!G.pages[p]);if(!rest.length||odd.length)stop('Which page? '+(odd.length?'Not known: '+odd.join(' ')+'. ':'')+'Pages: '+Object.keys(G.pages).join(' '),2);
  let why;try{git('fetch','-q','origin','main');why=deepReasons(git('diff','-U0',git('merge-base','origin/main','HEAD')));}catch(e){why=['the change could not be compared with the live app: '+String(e.message).split('\n')[0]];}
  if(why.length&&!force)stop('COMPLETE RUN NEEDED (node tests/run.js). The change may touch money, GST, stock or sync:\n  '+why.slice(0,12).join('\n  ')+(why.length>12?'\n  and '+(why.length-12)+' more':'')+'\nOnly if every line above is about looks: add --looks-only.',3);
  files=listFor(rest);
}
if(mode==='day'){
  const log=dayLog();if(!dayNeeds(log))stop('NOTHING TO DO: '+(log.length?'the newest change ('+log[0].h+') already had a complete run.':'nothing went live since yesterday.'),0);
  if(git('rev-parse','HEAD')!==git('rev-parse','origin/main')||git('status','--porcelain','--untracked-files=no'))stop('NOT STARTED. Be on the live version first: git checkout --detach origin/main',2);
  console.log('Checking the live version. Changes since yesterday: '+log.map(x=>x.h).join(' '));
}
// ── running ──
const out=process.env.LOGS||fs.mkdtempSync(path.join(os.tmpdir(),'vc-tests-'));fs.mkdirSync(out,{recursive:true});
const live=new Set();['SIGINT','SIGTERM'].forEach(s=>process.on(s,()=>{live.forEach(k=>k());process.exit(130);}));
const run=f=>new Promise(res=>{
  const t=Date.now(),lf=path.join(out,f+'.log'),log=fs.openSync(lf,'w'),p=spawn(process.execPath,[path.join(__dirname,f)],{stdio:['ignore',log,log],detached:true});
  const kill=()=>{try{process.kill(-p.pid,'SIGKILL');}catch(e){}};live.add(kill);
  let late=false;const k=setTimeout(()=>{late=true;kill();},limit);
  p.on('close',code=>{clearTimeout(k);live.delete(kill);fs.closeSync(log);const s=fs.readFileSync(lf,'utf8');
    const pass=(s.match(/^(PASS|✅)/gmu)||[]).length,fail=(s.match(/^(FAIL|❌)/gmu)||[]).length;
    res({f,ok:code===0&&!fail&&pass>0,why:late?'took too long and was stopped':code!==0?'exit '+code:fail?'':pass?'':'no test ran',pass,fail,sec:(Date.now()-t)/1000,log:s});});
});
(async()=>{
  // the longest first, so that no long one is left running alone at the end
  const size=f=>(fs.readFileSync(path.join(__dirname,f),'utf8').match(/waitForTimeout|W\(p|openApp|T\(|P\(/g)||[]).length;
  const t0=Date.now(),q=files.map(f=>[size(f),f]).sort((a,b)=>b[0]-a[0]).map(x=>x[1]),bad=[],times=[];let n=0,pass=0;
  console.log((files.length===all.length?'COMPLETE RUN: ':mode==='small'?'SMALL RUN ('+rest.join(', ')+' + main): ':'PART: ')+files.length+' of '+all.length+' test files, '+jobs+' at a time. Logs: '+out);
  await Promise.all(Array.from({length:Math.min(jobs,q.length)},async()=>{while(q.length){const r=await run(q.shift());n++;pass+=r.pass;times.push([r.sec,r.f,r.pass]);
    console.log((r.ok?'ok   ':'FAIL ')+n+'/'+files.length+' '+r.f+' '+r.pass+' passed'+(r.fail?', '+r.fail+' failed':'')+' '+r.sec.toFixed(0)+'s'+(r.ok?'':' '+r.why));if(!r.ok)bad.push(r);}}));
  bad.forEach(r=>{console.log('\n── '+r.f+' ── '+r.why);const l=r.log.split('\n');let any=false;l.forEach((x,i)=>{if(/^(FAIL|❌)/u.test(x)){any=true;console.log(l.slice(i,i+4).join('\n'));}});if(!any)console.log(l.slice(-12).join('\n'));});
  const day=(t,m)=>new Date(t+m*6e4).toISOString().slice(0,10);
  if(bad.length)for(const [m,w] of [[330,'midnight in India'],[0,'5:30 am in India, midnight UTC']])if(day(t0,m)!==day(Date.now(),m))console.log('\nNOTE: '+w+' passed during this run. A test that made its dates before it can fail for that alone: look at the dates in the failure, and run that file once more.');
  fs.writeFileSync(path.join(out,'times.txt'),times.sort((a,b)=>b[0]-a[0]).map(x=>x[0].toFixed(1)+' '+x[1]+' '+x[2]).join('\n')+'\n');
  console.log('\n'+(bad.length?bad.length+' of '+files.length+' files FAILED: '+bad.map(r=>r.f).join(' '):'All '+files.length+' files passed')+' ('+pass+' checks) in '+((Date.now()-t0)/60000).toFixed(1)+' min');
  if(!bad.length&&mode!=='only')console.log('Line for the commit: Tests: '+(files.length===all.length?'complete':'small ('+rest.join(', ')+')'));
  process.exit(bad.length?1:0);
})();
