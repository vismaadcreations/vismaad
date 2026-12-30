// The test runner itself: a failure, a crash, a hang or an empty test file is never reported as passed; a change that may touch
// money, GST, stock or sync is sent to the complete run; the end-of-day run starts only when it is needed.
const assert=require('assert'),fs=require('fs'),os=require('os'),path=require('path'),{spawnSync,execFileSync}=require('child_process');
const R=require('./run');const tests=[],T=(n,f)=>tests.push({n,f});
const diff=(file,...l)=>'diff --git a/'+file+' b/'+file+'\n--- a/'+file+'\n+++ b/'+file+'\n@@ -1 +1 @@\n'+l.join('\n');
// a small made-up project with its own tests folder
function box(files,groups){const d=fs.mkdtempSync(path.join(os.tmpdir(),'vc-run-')),t=path.join(d,'tests');fs.mkdirSync(t);
  fs.copyFileSync(path.join(__dirname,'run.js'),path.join(t,'run.js'));fs.writeFileSync(path.join(t,'groups.js'),groups||"exports.main='a';exports.pages={p:'b c d e f'};");
  Object.entries(files).forEach(([n,s])=>fs.writeFileSync(path.join(t,'test_'+n+'.js'),s));return d;}
const go=(d,...a)=>{const r=spawnSync(process.execPath,[path.join(d,'tests','run.js'),...a],{encoding:'utf8',env:{...process.env,LOGS:path.join(d,'logs')}});return{code:r.status,out:r.stdout+r.stderr};};
const OK="console.log('PASS x')",ALL={a:OK,b:OK,c:OK,d:OK,e:OK,f:OK};
const git=(d,...a)=>execFileSync('git',['-c','user.name=t','-c','user.email=t@example.com','-c','commit.gpgsign=false',...a],{cwd:d,encoding:'utf8',stdio:['ignore','pipe','pipe']});
function repo(){const d=box(ALL),o=fs.mkdtempSync(path.join(os.tmpdir(),'vc-org-'));git(o,'init','-q','--bare','-b','main');fs.writeFileSync(path.join(d,'tests','test_g.js'),OK);fs.writeFileSync(path.join(d,'tests','groups.js'),"exports.main='a';exports.pages={p:'b c d e f',q:'g'};");fs.writeFileSync(path.join(d,'index.html'),'<p>a</p>\n');fs.writeFileSync(path.join(d,'.gitignore'),'logs\n');
  git(d,'init','-q','-b','main');git(d,'add','.');git(d,'commit','-qm','old','--date=2026-01-01T00:00:00Z');git(d,'remote','add','origin',o);git(d,'push','-q','origin','main');return d;}
const commit=(d,file,text,msg)=>{fs.mkdirSync(path.dirname(path.join(d,file)),{recursive:true});fs.appendFileSync(path.join(d,file),text+'\n');git(d,'add','.');git(d,'commit','-qm',msg);git(d,'push','-q','origin','main');};

T('every test file is in a list, and every name in the lists has a file',()=>assert.deepEqual(R.listErrors(),[]));
T('a small run always has the main tests, for every page',()=>{const G=require('./groups');for(const p of Object.keys(G.pages)){const l=R.listFor([p]).map(R.nameOf);for(const m of G.main.split(' '))assert.ok(l.includes(m),p+' '+m);assert.ok(l.length<R.all.length/2,p+' '+l.length);}});
T('a change of looks alone may use a small run',()=>assert.deepEqual(R.deepReasons(diff('index.html','-.sc-n{font-size:14px;color:#333}','+.sc-n{font-size:15px;color:#222}','+LAST_CHANGE: 30-Dec-2026 - v1: stock and GST words in the note','+(AB1) sync words in the note','+// save() in a comment')),[]));
T('money, GST, stock, sync and saving ask for the complete run',()=>{for(const l of ['save();','inv.grandTotal=x;','const g=gstAmt;','p.qtySold++;','syncAll();','gsWriteConfirmed(a,b)','_ivMerge(a)',"lsSet('vc_x',1)",'i.dsPaidDate=d','<b id="gst-total">'])for(const s of '+-')assert.equal(R.deepReasons(diff('index.html',s+l)).length,1,s+l);});
T('the Sheet side and the shared test files ask for the complete run',()=>{for(const f of ['apps-script/Code.gs','tests/harness.js','tests/run.js'])assert.equal(R.deepReasons(diff(f,'+x')).length,1,f);assert.deepEqual(R.deepReasons(diff('tests/test_a_v1.js','+save()')),[]);});
T('end of day: needed only when the newest change had no complete run',()=>{assert.equal(R.dayNeeds([]),false);assert.equal(R.dayNeeds([{msg:'v1\n\nTests: complete'}]),false);assert.equal(R.dayNeeds([{msg:'v2\n\nTests: small (sales)'},{msg:'v1\n\nTests: complete'}]),true);assert.equal(R.dayNeeds([{msg:'v2'}]),true);assert.equal(R.dayNeeds([{msg:'v2 says Tests: complete in a sentence'}]),true);});
T('all pass: exit 0 and the line for the commit',()=>{const r=go(box(ALL));assert.equal(r.code,0,r.out);assert.match(r.out,/All 6 files passed \(6 checks\)/);assert.match(r.out,/Tests: complete/);});
T('failed check, crash, hang, empty file, "FAIL" with exit 0: each one is reported and nothing is tried twice',()=>{
  const d=box({...ALL,b:"console.log('PASS y');console.log('FAIL z\\n  why');process.exit(1)",c:"console.log('PASS y');throw Error('boom')",d:"console.log('PASS y');setInterval(()=>{},1e3)",e:'',f:"require('fs').appendFileSync(__dirname+'/n','x');console.log('FAIL q')"}),r=go(d,'--limit','3');
  assert.equal(r.code,1);assert.match(r.out,/5 of 6 files FAILED/);for(const w of ['FAIL z','boom','took too long','no test ran','FAIL q'])assert.ok(r.out.includes(w),w+'\n'+r.out);assert.equal(fs.readFileSync(path.join(d,'tests','n'),'utf8'),'x');assert.ok(!/Tests: complete/.test(r.out));});
T('a test file that is in no list stops the run before it starts',()=>{const r=go(box({...ALL,newone:OK}));assert.equal(r.code,2);assert.match(r.out,/test_newone\.js is in no list/);});
T('an unknown page, a missing page or a bare word is not guessed',()=>{const d=box(ALL);for(const a of [['--small','sale'],['--small'],['p'],['--only','zzz']]){const r=go(d,...a);assert.equal(r.code,2,a.join(' ')+r.out);}});
T('small run in a project: looks run small, stock is refused, not comparable is refused',()=>{const d=repo();fs.appendFileSync(path.join(d,'index.html'),'<p class="new">b</p>\n');let r=go(d,'--small','p');assert.equal(r.code,0,r.out);assert.match(r.out,/SMALL RUN \(p \+ main\): 6 of 7/);assert.match(r.out,/Tests: small \(p\)/);
  fs.appendFileSync(path.join(d,'index.html'),'<script>p.qtySold=1</script>\n');r=go(d,'--small','p');assert.equal(r.code,3,r.out);assert.match(r.out,/COMPLETE RUN NEEDED/);assert.equal(go(box(ALL),'--small','p').code,3);});
T('end of day in a project: small change runs, complete or only photos does nothing, not on the live version stops',()=>{const d=repo();
  commit(d,'assets/products/1/a.jpg','x','photo');let r=go(d,'--day');
  commit(d,'index.html','<p>1</p>','v1\n\nTests: small (p)');r=go(d,'--day');assert.equal(r.code,0,r.out);assert.match(r.out,/COMPLETE RUN: 7 of 7/);
  commit(d,'index.html','<p>2</p>','v2\n\nTests: complete');r=go(d,'--day');assert.equal(r.code,0,r.out);assert.match(r.out,/NOTHING TO DO/);
  commit(d,'assets/products/1/b.jpg','x','photo');assert.match(go(d,'--day').out,/NOTHING TO DO/);
  commit(d,'index.html','<p>3</p>','v3');git(d,'checkout','-q','HEAD~1');r=go(d,'--day');assert.equal(r.code,2,r.out);assert.match(r.out,/Be on the live version/);});
(async()=>{let bad=0;for(const t of tests){try{await t.f();console.log('PASS',t.n);}catch(e){bad++;console.log('FAIL',t.n,'\n   ',String(e.message).split('\n').slice(0,12).join(' | ').slice(0,900));}}console.log(`\n${tests.length-bad} passed, ${bad} failed`);process.exit(bad?1:0);})();
