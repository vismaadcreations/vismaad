// v15.38.0: a suit typed on the bill (not in Inventory) gets its HSN from the fabric name. Made-up data only.
const {makeBackend,openApp,waitIdle}=require('./harness');const assert=require('assert');
const P=(no,name,hsn)=>({prodNo:no,name,hsn,fabric:'',sellPrice:1500,cost:900,qty:3,qtyOriginal:3,dateAdded:'2026-11-01',variants:[],updatedAt:'2026-12-01T00:00:00Z'});
const STK=[P(3,'Velvet Suit','580110'),P(145,'Pink Suit','500720'),P(146,'Cotton Print','')];
const PHONE={width:390,height:844},LAPTOP={width:1366,height:720};
const tests=[];const T=(n,f)=>tests.push({n,f});
const app=(n,f,vp)=>T(n,async()=>{
  const be=makeBackend();be.sheets.Inventory=STK.map(p=>Object.assign({},p,{variants:'[]'}));
  const p=await openApp(be,{vc_stk:STK});
  try{await p.setViewportSize(vp||PHONE);await p.waitForTimeout(1200);await waitIdle(p,60000);
    await p.evaluate(()=>showPage('invoice',document.getElementById('bnav-invoice')||null));await p.waitForTimeout(300);
    await f(p);assert.deepEqual(p.errors,[]);
  }finally{await p.close2();}
});
const id=(p,n=0)=>p.evaluate(n=>items[n].id,n);
const hsn=(p,n=0)=>p.evaluate(n=>[items[n].hsn,document.getElementById('ihsn-'+items[n].id).value],n);
const note=(p,n=0)=>p.evaluate(n=>document.getElementById('ihsnn-'+items[n].id).textContent,n);
const both=c=>[c,c];
async function hand(p,desc){const i=await id(p);await p.fill('#iprice-'+i,'1500');if(desc!=null)await p.fill('#idesc-'+i,desc);return i;}

// ── fabric matching (unit) ──
const C='520852',SILK='500720',SYN='540754',ART='540831',MIX='551512',POLY='551211',WOOL='511211',VEL='580110',LIN='530919',KNIT='600632',HC='520952';
const CASES=[
  // plain names, as before
  ['Cotton suit',C],['COTTON SUIT',C],['Pure cotton printed',C],['Lawn cotton',C],['Pakistani lawn',C],['Khadi',C],['Mulmul suit',C],['Phulkari cotton',C],['Heavy cotton',HC],
  ['Silk suit',SILK],['Cotton silk suit',SILK],['Chanderi silk',SILK],['Dola silk',SILK],['Banarasi suit',SILK],['Tissue silk',SILK],['Georgette chikankari',SYN],['Organza suit',SYN],['Net suit',SYN],['Netted suit',SYN],['Pure crepe',SYN],
  ['Viscose georgette',ART],['Rayon suit',ART],['Modal suit',ART],['Muslin suit',MIX],['Viscose suit',MIX],['Polyester suit',POLY],['Velvet suit',VEL],['Pashmina suit',WOOL],['Woollen suit',WOOL],['Wool suit',WOOL],['Linen suit',LIN],['Lycra',KNIT],['Knitted suit',KNIT],
  // follows the suit, not the dupatta (or the bottom)
  ['Cotton suit with chiffon dupatta',C],['Cotton suit chiffon dupatta',C],['Cotton suit with net dupatta',C],['Cotton suit with silk dupatta',C],['Cotton, chiffon dupatta',C],['Cotton chiffon dupatta',C],['Chiffon dupatta with cotton suit',C],['Silk dupatta cotton suit',C],
  ['Cotton suit + organza dupatta',C],['Cotton suit (pure chiffon dupatta)',C],['Cotton suit with pure chiffon red dupatta',C],['Cotton suit chiffon dupata',C],['Cotton suit santoon bottom chiffon dupatta',C],['Cotton suit with santoon bottom',C],['Georgette suit with silk dupatta',SYN],['Silk suit with cotton bottom',SILK],['Cotton suit dupatta chiffon',C],
  ['Cotton suit with dupatta',C],['Red suit with chiffon dupatta',''],['Pink suit with dupatta',''],['Chiffon dupatta',SYN],['Red silk dupatta',SILK],['Pink suit with chiffon dupatta Cotton',C],
  // art silk, poly cotton, cotton satin
  ['Art silk suit',ART],['Artsilk',ART],['Art-silk',ART],['Artificial silk',ART],['Poly cotton suit',MIX],['Poly-cotton',MIX],['Polycotton',MIX],['Cotton satin suit',C],['Satin cotton',C],['Satin suit',SYN],
  // a fabric word hidden inside another word
  ['Magnet print cotton',C],['Garnet cotton',C],['Garnet suit',''],['Cabinet pink suit',''],['Compiled cotton',C],['Crayon print suit',''],
  // spellings
  ['Jorjet suit',SYN],['Gorgette suit',SYN],['Georgett suit',SYN],['Shiffon suit',SYN],['Chifon',SYN],['Coton suit',C],['Cottan suit',C],['Lilen suit',LIN],['Velvat suit',VEL],['Organja suit',SYN],['Mul mul suit',C],['Malmal suit',C],
  // joined words and plurals still work
  ['Cottonsuit',C],['Cottons',C],['Silksuit',SILK],
  // nothing to go by
  ['Unstitched Suit',''],['Pink suit',''],['',''],['   ',''],['12345',''],['<img src=x onerror=alert(1)>','']
];
app('fabric matching: '+CASES.length+' names',async p=>{
  const got=await p.evaluate(a=>a.map(x=>guessHsnFromName(x)),CASES.map(c=>c[0]));
  const bad=CASES.map((c,i)=>[c[0],c[1],got[i]]).filter(x=>x[1]!==x[2]);
  assert.deepEqual(bad,[]);
});
app('fabric matching: odd input never throws and long text is quick',async p=>{
  const r=await p.evaluate(()=>{const o=[null,undefined,0,123,{},[],true].map(x=>guessHsnFromName(x));
    const t=performance.now();['a '.repeat(50000)+'dupatta','dupatta '.repeat(20000),'cotton'.repeat(20000),'with '.repeat(20000)].forEach(x=>guessHsnFromName(x));return{o,ms:performance.now()-t};});
  assert.ok(r.o.every(x=>x===''),JSON.stringify(r.o));assert.ok(r.ms<200,'took '+r.ms);
});

// ── bill page ──
for(const [d,vp] of [['phone',PHONE],['laptop',LAPTOP]])for(const m of ['walk','online'])
app('bill, '+m+', '+d+': typing the fabric fills the HSN box',async p=>{
  await p.evaluate(m=>vcFormMode(m),m);const i=await hand(p,'');
  await p.type('#idesc-'+i,'Cotton suit with chiffon dupatta');
  assert.deepEqual(await hsn(p),both(C));assert.ok(await p.locator('#ihsn-'+i).isVisible());
  await p.fill('#idesc-'+i,'Silk suit');assert.deepEqual(await hsn(p),both(SILK));
  assert.ok(await p.evaluate(()=>document.documentElement.scrollWidth<=innerWidth+1));
},vp);
app('no fabric in the name: 540754 and a note to check; the note goes when a fabric is typed',async p=>{
  const i=await hand(p,'Pink suit');assert.deepEqual(await hsn(p),both(SYN));assert.match(await note(p),/check/i);
  await p.fill('#idesc-'+i,'Pink cotton suit');assert.deepEqual(await hsn(p),both(C));assert.doesNotMatch(await note(p),/check/i);
  await p.fill('#idesc-'+i,'Pink suit');assert.deepEqual(await hsn(p),both(SYN));assert.match(await note(p),/check/i);
});
app('no note on an empty new line',async p=>{assert.equal(await note(p),'');});
app('an HSN typed by hand is kept, also after the row is drawn again',async p=>{
  const i=await hand(p,'Cotton suit');await p.fill('#ihsn-'+i,'581092');
  await p.fill('#idesc-'+i,'Silk suit');assert.deepEqual(await hsn(p),both('581092'));assert.equal(await note(p),'');
  await p.evaluate(()=>addItem());await p.fill('#idesc-'+i,'Net suit');assert.deepEqual(await hsn(p),both('581092'));
});
app('HSN box emptied: filled again from the fabric on leaving it',async p=>{
  const i=await hand(p,'Cotton suit');await p.fill('#ihsn-'+i,'');await p.locator('#ihsn-'+i).blur();
  assert.deepEqual(await hsn(p),both(C));
});
app('a product keeps its saved HSN; its description does not change it',async p=>{
  const i=await id(p);await p.fill('#iprod-'+i,'145');assert.deepEqual(await hsn(p),both(SILK));assert.equal(await note(p),'');
  await p.evaluate(()=>{_vcShowAll=true;vcShowAllApply();});
  await p.fill('#idesc-'+i,'Cotton suit');assert.deepEqual(await hsn(p),both(SILK));
});
app('a product with no HSN saved gets it from its name',async p=>{
  const i=await id(p);await p.fill('#iprod-'+i,'146');assert.deepEqual(await hsn(p),both(C));
});
app('product number cleared, or not in Inventory: its HSN does not stay',async p=>{
  const i=await id(p);await p.fill('#iprod-'+i,'3');assert.deepEqual(await hsn(p),both(VEL));
  await p.fill('#iprod-'+i,'');assert.deepEqual(await hsn(p),both(SYN));
  await p.type('#iprod-'+i,'399');assert.deepEqual(await hsn(p),both(SYN));
});
app('HSN typed by hand comes back when a number passes over a product',async p=>{
  const i=await hand(p,'Pink suit');await p.fill('#ihsn-'+i,'581092');await p.type('#iprod-'+i,'399');
  assert.deepEqual(await hsn(p),both('581092'));
});
app('dropship line: picked HSN is on the saved bill and in the GST pack; helper fields are not saved',async p=>{
  const i=await hand(p,'Cotton suit with chiffon dupatta');
  await p.evaluate(i=>{suppliers.push({id:'S1',name:'Test Supplier'});toggleDSItem(i);updateItemDS(i,'dsSupId','S1','Test Supplier');S.gstin='03AAAAA0000A1Z5';_invSyncedThisSession=true;},i);
  assert.deepEqual(await hsn(p),both(C));
  await p.fill('#vc-pay-cash','1500');
  await p.locator('#ui-invbar').getByRole('button',{name:'Generate Invoice'}).click();await p.waitForTimeout(1500);
  const b=await p.evaluate(()=>({n:invoices.length,l:invoices[0].itemsArr[0],pack:_gpInvLines(invoices[0]).lines.map(x=>x.hsn),html:getInvHtml(invoices[0],'')}));
  assert.equal(b.n,1);assert.equal(b.l.hsn,C);assert.ok(!Object.keys(b.l).some(k=>/hsnHand/i.test(k)),JSON.stringify(b.l));
  assert.deepEqual(b.pack,[C]);assert.match(b.html,/520852/);
});
app('saved bills are not changed',async p=>{
  const r=await p.evaluate(()=>expandItems([{desc:'Cotton suit',hsn:'540754',unitPrice:10,qty:1},{desc:'Cotton suit',unitPrice:10,qty:1}]).map(x=>x.hsn));
  assert.deepEqual(r,[SYN,SYN]);
});
app('order slip loaded back: HSN typed by hand is still kept',async p=>{
  const i=await hand(p,'Cotton suit');await p.fill('#ihsn-'+i,'581092');
  await p.evaluate(()=>{window.print=()=>{};window.open=()=>null;vcPrint=()=>{};vcMakeOrderSlip();vcSlipLoad(String(orderSlips[0].id));});
  assert.deepEqual(await hsn(p),both('581092'));
  await p.fill('#idesc-'+await id(p),'Silk suit');assert.deepEqual(await hsn(p),both('581092'));
});
app('customer tabs: HSN typed by hand survives leaving and coming back',async p=>{
  const i=await hand(p,'Cotton suit');await p.fill('#ihsn-'+i,'581092');
  await p.evaluate(()=>{const s=JSON.parse(JSON.stringify(vcTabSnap()));vcTabApply(s);});
  await p.fill('#idesc-'+await id(p),'Silk suit');assert.deepEqual(await hsn(p),both('581092'));
});
app('bulk import picks the HSN for each suit',async p=>{
  const r=await p.evaluate(async()=>{let got;showBulkPreview=rows=>{got=rows;};
    const csv='Invoice Date,Customer Name,State,Suit 1 Name,Suit 1 Price,Suit 2 Name,Suit 2 Price,Suit 3 Name,Suit 3 Price\n12-12-2026,Test Customer,Punjab,Cotton suit,1000,Art silk suit,1200,Pink suit,900';
    handleBulkUpload({target:{files:[new File([csv],'t.csv',{type:'text/csv'})],value:''}});
    for(let i=0;i<50&&!got;i++)await new Promise(x=>setTimeout(x,50));return got[0].itemsArr.map(i=>i.hsn);});
  assert.deepEqual(r,[C,ART,SYN]);
});
app('add a suit to Inventory: the corrected matching is used there too',async p=>{
  const r=await p.evaluate(()=>{_hsnManual.ip=false;initHsnSelect('ip',DEFAULT_HSN);document.getElementById('ip-name').value='Cotton suit with chiffon dupatta';onProductNameInput('ip');return document.getElementById('ip-hsn').value;});
  assert.equal(r,C);
});
app('code typed in Description or HSN stays plain text',async p=>{
  const x='"><img src=x onerror="window.__x=1">cotton';const i=await hand(p,x);await p.fill('#ihsn-'+i,x);
  await p.evaluate(()=>renderItems());await p.waitForTimeout(200);
  assert.equal(await p.evaluate(()=>window.__x),undefined);assert.equal(await p.locator('#items-container img').count(),0);
});
(async()=>{let bad=0;for(const t of tests){try{await t.f();console.log('PASS',t.n);}catch(e){bad++;console.log('FAIL',t.n,'\n   ',String(e.stack||e).split('\n').slice(0,12).join('\n    '));}}
console.log((tests.length-bad)+'/'+tests.length+' passed');process.exit(bad?1:0);})();
