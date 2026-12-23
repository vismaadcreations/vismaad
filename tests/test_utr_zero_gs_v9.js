// Code.gs v9 (with app v14.92.0): a reference starting with 0 is saved as text, and old rows that lost the 0 still match.
const fs=require('fs'),vm=require('vm'),assert=require('assert');
const FILE=process.env.GS||require('path').join(__dirname,'..','apps-script','Code.gs');
const src=fs.readFileSync(FILE,'utf8');
const pick=name=>{const i=src.indexOf('function '+name+'(');if(i<0)throw new Error('missing '+name);let d=0,j=src.indexOf('{',i);for(;j<src.length;j++){if(src[j]==='{')d++;else if(src[j]==='}'&&--d===0)break;}return src.slice(i,j+1);};
const ctx={};vm.createContext(ctx);
vm.runInContext('var PAY_PART_MAX=199900;var SMS_MAX=1000;'+['safeCell','parseBankSms','payCleanUtr','payUtrFix','_payCents','_payTime','_payRecMap','payParts','_payCovered','_payWants','payMatch'].map(pick).join('\n'),ctx);
const tests=[];const T=(n,f)=>tests.push({n,f});
const SMS='INR 2344.92 credited\nA/c no. XX1045\n16-12-26, 10:17:41 IST\nUPI/P2A/012345678901/SAMPLE PAYER/BARB/Paym - Axis Bank';

T('safeCell keeps the first 0 of a number written as text',()=>{
  const s=ctx.safeCell;
  assert.equal(s('012345678901'),"'012345678901");assert.equal(s('0098'),"'0098");
  assert.equal(s('634400000229'),'634400000229');assert.equal(s('0'),'0');assert.equal(s('0.5'),'0.5');
  assert.equal(s(12345678901),12345678901);assert.equal(s(''),'');assert.equal(s('=1+1'),"'=1+1");
  assert.equal(s('+91 90000 00045'),'+91 90000 00045');assert.equal(s('2026-12-16'),'2026-12-16');
  assert.equal(s('M1796800000000785'),'M1796800000000785');
});
T('The real SMS is read with the full reference',()=>{
  const r=ctx.parseBankSms(SMS,'1045');assert.equal(r.ok,true);assert.equal(r.utr,'012345678901');assert.equal(r.amount,2344.92);assert.equal(r.txnAt,'2026-12-16T10:17:41+05:30');
});
T('payUtrFix (Code.gs copy) behaves like the app',()=>{
  const f=ctx.payUtrFix;
  assert.equal(f({id:'U012345678901',utr:'12345678901'}).utr,'012345678901');
  assert.equal(f({id:'U112345678901',utr:'12345678901'}).utr,'12345678901');
  assert.equal(f({id:'UM1796800000000785',utr:'M1796800000000785'}).utr,'M1796800000000785');
  assert.equal(f(null),null);
});
T('Email matching: an old sheet row that lost its 0 still finds the waiting sale',()=>{
  const claims=[{id:'C1',price:'2345',amount:'2344.92',createdAt:'2026-12-15T11:22:52.139Z',status:'open'}];
  const alerts=[{id:'U012345678901',utr:'12345678901',amount:'2344.92',txnAt:'2026-12-16T10:17:41+05:30'}].map(ctx.payUtrFix);
  const links=ctx.payMatch(alerts,[],claims);
  assert.deepEqual(JSON.parse(JSON.stringify(links)),[{utr:'012345678901',claimId:'C1'}]);
});
T('payNotifyByEmail reads its rows through payUtrFix',()=>{
  const body=pick('payNotifyByEmail');
  assert.ok(/readSheet\('PayRecs'\)\.rows\.map\(payUtrFix\)/.test(body)&&/readSheet\(BANK_TAB\)\.rows\.map\(payUtrFix\)/.test(body));
});
let pass=0,fail=0;for(const t of tests){try{t.f();pass++;console.log('PASS',t.n);}catch(e){fail++;console.log('FAIL',t.n,'\n   ',e.message);}}
console.log(`\n${pass} passed, ${fail} failed`);process.exit(fail?1:0);
