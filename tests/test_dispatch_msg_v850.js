// v15.49.0: the short dispatch message.
const {makeBackend,openApp,waitIdle}=require('./harness');
const assert=require('assert');
const VIDEO='We request you to record a short video while opening your package. It is the only way we can assist you with refund or exchange requests in case of missing or defective products.';
const L='https://example.com/t/?1',IP='CP111111111IN',DT='7D132636790',BD='12345678901';
const T=[];const t=(n,a,want)=>T.push({n,a,want});
const msg=(first,lines)=>'Dear Asha Rani,\n\n'+first+'\n\n'+lines.join('\n')+'\n\n'+VIDEO+'\n\nVismaad Creations';
const one='Your order has been dispatched.';
t('One India Post parcel',[[IP],'Asha Rani','2026-12-29','indiapost',null,L],msg(one,['India Post tracking no.: '+IP,'Expected delivery: 02 to 07 Jan 2027','Track here: '+L]));
t('DTDC, dates across the new year',[[DT],'Asha Rani','2026-12-28','dtdc',null,L],msg(one,['DTDC tracking no.: '+DT,'Expected delivery: 30 Dec 2026 to 02 Jan 2027','Track here: '+L]));
t('Blue Dart, dates across two months',[[BD],'Asha Rani','2027-01-28','bluedart',null,L],msg(one,['Blue Dart tracking no.: '+BD,'Expected delivery: 30 Jan to 02 Feb 2027','Track here: '+L]));
t('Two parcels with two couriers',[[IP,DT],'Asha Rani','2026-12-22','indiapost',null,L],msg('Your order has been dispatched in 2 parcels.',['Parcel 1, India Post: '+IP,'Parcel 2, DTDC: '+DT,'Expected delivery: 24 to 31 Dec 2026','Track here: '+L]));
t('No link on this device: the courier website instead',[[IP],'Asha Rani','2026-12-29','indiapost',null,''],msg(one,['India Post tracking no.: '+IP,'Expected delivery: 02 to 07 Jan 2027','Track here: www.indiapost.gov.in']));
t('No link, two couriers',[[IP,DT],'Asha Rani','2026-12-22','indiapost',null,''],msg('Your order has been dispatched in 2 parcels.',['Parcel 1, India Post: '+IP,'Parcel 2, DTDC: '+DT,'Expected delivery: 24 to 31 Dec 2026','Track here: www.indiapost.gov.in, www.dtdc.in']));
t('Courier chosen by hand for an unknown number',[['ODD-55'],'Asha Rani','2026-12-28','indiapost',{'ODD-55':'dtdc'},L],msg(one,['DTDC tracking no.: ODD-55','Expected delivery: 30 Dec 2026 to 02 Jan 2027','Track here: '+L]));
(async()=>{let bad=0;const page=await openApp(makeBackend(),{});
  try{await waitIdle(page,60000);
    for(const x of T){try{assert.equal(await page.evaluate(a=>buildTrackingMessage(...a),x.a),x.want);console.log('PASS',x.n)}catch(e){bad++;console.log('FAIL',x.n,e.message)}}
    try{for(const d of['','garbage',null,undefined])assert.match(await page.evaluate(d=>buildTrackingMessage(['CP111111111IN'],'A & <b>',d,'indiapost',null,''),d),/^Dear A & <b>,[\s\S]*\nExpected delivery: \d\d [^\n]*20\d\d\n/);console.log('PASS Blank or unreadable date counts from today')}catch(e){bad++;console.log('FAIL dates',e.message)}
    assert.deepEqual(page.errors,[]);
  }finally{await page.close2()}
  console.log(bad?bad+' failed':'ALL PASS');process.exit(bad?1:0)})().catch(e=>{console.log('FAIL',e);process.exit(1)});
