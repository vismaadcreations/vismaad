// v14.91.0: bill PDFs draw each bill on its own A4 page (no long strip cut into pages, which overlapped on iPhone).
const {makeBackend,openApp,waitIdle}=require('./harness');
const assert=require('assert');const fs=require('fs');const {execFileSync}=require('child_process');const path=require('path');const os=require('os');
const tests=[];const T=(n,f)=>tests.push({n,f});
async function start(vp){
  const be=makeBackend();
  const page=await openApp(be,{vc_s:{address:'A',phone:'9',bizName:'T'}});
  if(vp)await page.setViewportSize(vp);
  await page.waitForTimeout(1200);await waitIdle(page,60000);
  return {be,page};
}
const COLORS=n=>{const c=[];for(let i=0;i<n;i++){const h=i*360/n;c.push('hsl('+h+',90%,45%)');}return c;};
// pages: [{h:px}] each a .print-page filled with ONE colour from top to bottom
async function makePdf(page,heights){
  const b64=await page.evaluate(async(hs)=>{
    const cols=hs.map((h,i)=>'hsl('+(i*360/hs.length)+',90%,45%)');
    const html=hs.map((h,i)=>'<div class="print-page" style="padding:0!important;"><div style="height:'+h+'px;background:'+cols[i]+';"></div></div>').join('');
    const blob=await _vcHtmlPdfBlob(html);const ab=await blob.arrayBuffer();let s='';new Uint8Array(ab).forEach(c=>s+=String.fromCharCode(c));return btoa(s);},heights);
  const dir=fs.mkdtempSync(path.join(os.tmpdir(),'pdfp-'));const f=path.join(dir,'a.pdf');fs.writeFileSync(f,Buffer.from(b64,'base64'));
  execFileSync('pdftoppm',['-r','12',f,path.join(dir,'p')]);
  const pages=fs.readdirSync(dir).filter(x=>x.endsWith('.ppm')).sort().map(x=>readPpm(path.join(dir,x)));
  return pages;
}
function readPpm(f){const b=fs.readFileSync(f);let i=0,tok=[];while(tok.length<4){while(/\s/.test(String.fromCharCode(b[i])))i++;let s='';while(!/\s/.test(String.fromCharCode(b[i])))s+=String.fromCharCode(b[i++]);tok.push(s);}i++;
  const w=+tok[1],h=+tok[2];return{w,h,px:(x,y)=>{const o=i+(y*w+x)*3;return[b[o],b[o+1],b[o+2]];}};}
// distinct non-white colours on a page (hue buckets)
function hues(p){const set=new Set();for(let y=0;y<p.h;y+=2)for(let x=0;x<p.w;x+=2){const [r,g,b]=p.px(x,y);const mx=Math.max(r,g,b),mn=Math.min(r,g,b);if(mx-mn<60)continue;
  let h;if(mx===r)h=((g-b)/(mx-mn))%6;else if(mx===g)h=(b-r)/(mx-mn)+2;else h=(r-g)/(mx-mn)+4;set.add(Math.round(((h*60+360)%360)/9));}return set;}
T('40 bills of mixed length: one A4 page each, every page holds only its own bill',async()=>{
  const {page}=await start({width:390,height:844});
  try{
    const hs=[];for(let i=0;i<40;i++)hs.push([400,900,1123,1250,1400][i%5]); // up to 1.25 pages tall
    const pages=await makePdf(page,hs);
    assert.equal(pages.length,40);
    pages.forEach((p,i)=>{const hu=hues(p);assert.equal(hu.size<=2,true,'page '+(i+1)+' shows '+hu.size+' colours');
      const want=Math.round((i*360/40)/9);assert.ok([...hu].some(x=>Math.abs(x-want)<=1||Math.abs(x-want)>=39),'page '+(i+1)+' is its own bill');
      assert.ok(Math.abs(p.h/p.w-297/210)<0.02,'A4');});
  }finally{await page.close2();}
});
T('A very long bill gets its own pages; the next bill starts on a fresh page',async()=>{
  const {page}=await start({width:1280,height:800});
  try{
    const pages=await makePdf(page,[600,3000,600]);
    assert.equal(pages.length,1+3+1);
    const h=pages.map(p=>[...hues(p)]);
    assert.notDeepEqual(h[0],h[4]);assert.deepEqual(h[1],h[2]);assert.notDeepEqual(h[0],h[1]);
  }finally{await page.close2();}
});
T('Single bill PDF still works (Send bill PDF on WhatsApp path)',async()=>{
  const {page}=await start({width:390,height:844});
  try{
    const r=await page.evaluate(async()=>{const inv={id:'X',invNo:'INV/1',invDate:'2026-11-02',grandTotal:1050,shipping:0,discount:0,isGST:true,custName:'A',custState:'Punjab',isIntra:true,itemsArr:[{desc:'S',hsn:'540754',qty:1,unitPrice:1050}]};
      const b=await _vcInvPdfBlob(inv);return{t:b.type,n:b.size};});
    assert.equal(r.t,'application/pdf');assert.ok(r.n>2000);
  }finally{await page.close2();}
});
(async()=>{let pass=0,fail=0;for(const t of tests){const s=Date.now();try{await t.f();pass++;console.log('PASS',t.n,'('+(Date.now()-s)+'ms)');}catch(e){fail++;console.log('FAIL',t.n,'\n   ',(e&&e.stack||String(e)).split('\n').slice(0,4).join('\n    '));}}
  console.log('\n'+pass+' passed, '+fail+' failed');process.exit(fail?1:0);})();
