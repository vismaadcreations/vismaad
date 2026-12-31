// Vismaad Creations: a supplier's dropship account (v1.0.0). Everything from the sheet goes in as text, never as HTML.
(function(){
'use strict';
const API='https://script.google.com/macros/s/AKfycbwpfwN3NXnsxyOnYUyiMvEYCLJJaqzFqzuIWMSJ2XLucP6LEHZ4nLhGuuew2HtDmEIgbQ/exec';
const $=id=>document.getElementById(id),str=v=>typeof v==='string'?v:'';
// ── same as in index.html (tests/test_supplier_link checks it) ──
function supCalc(l){
  const p=v=>Math.round((v||0)*100),sum=(x,k)=>x.reduce((a,b)=>a+p(b[k]),0)/100,due=[],paid=[],by={};
  l.forEach(e=>{
    const co=e.c===null||e.c>0,ho=e.h===null||e.h>0,dc=co&&!e.cp,dh=ho&&!e.hp,pc=co&&!!e.cp,one=pc&&e.cp===e.hp,ph=!!e.hp&&(e.h>0||e.h===null&&one);
    const part=(c,h)=>({e,c,h,a:(p(c)+p(h))/100,miss:c===null||h===null});
    if(dc||dh)due.push(part(dc?e.c:undefined,dh?e.h:undefined));
    const add=(k,x)=>{x.on=k;paid.push(x);(by[k]=by[k]||[]).push(x);};
    if(one&&ph)add(e.cp,part(e.c,e.h));else{if(pc)add(e.cp,part(e.c));if(ph)add(e.hp,part(undefined,e.h));}
  });
  const rank=k=>k==='adv'?'1':k==='x'?'0':k,groups=Object.keys(by).sort((a,b)=>rank(a)<rank(b)?1:-1).map(k=>({on:k,l:by[k],sum:sum(by[k],'a')}));
  const d=sum(due,'a'),pd=sum(paid,'a');
  return{due,paid,groups,back:l.filter(e=>e.r),dueSum:d,paidSum:pd,total:Math.round((d+pd)*100)/100,suits:l.reduce((a,e)=>a+(e.r?0:e.q),0),miss:due.filter(x=>x.miss).length};
}
function supDay(d,now){
  const m=/^(\d{4})-(\d{2})-(\d{2})/.exec(d||'');if(!m)return'';
  return+m[3]+' '+['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'][m[2]-1]+(m[1]===String(now).slice(0,4)?'':' '+m[1]);
}
const supInr=n=>'₹'+(n||0).toLocaleString('en-IN',{minimumFractionDigits:Number.isInteger(n||0)?0:2,maximumFractionDigits:2});
const supOn=(k,now)=>k==='adv'?'Paid in advance':k==='x'?'Paid':'Paid on '+supDay(k,now);
const supBack=e=>e.r==='due'?'Refund due to us':e.r==='got'?'Refund received':'Nothing due';
// ── end of the same part ──
const el=(t,c,x)=>{const n=document.createElement(t);if(c)n.className=c;if(x!==undefined)n.textContent=x;return n};
const today=()=>new Date(Date.now()+330*6e4).toISOString().slice(0,10);
let D=null,tab='due';
const amt=v=>v===null?'To be added':supInr(v);
function row(x){
  const e=x.e,d=el('details'),s=el('summary'),l=el('span'),only=x.c===undefined?'only shipping':x.h===undefined&&(e.h===null||e.h>0)?'only suit':'';
  l.append(el('b','',e.s+(e.q>1?' × '+e.q:'')),el('small','',[supDay(e.d,today()),e.n,only].filter(Boolean).join(' · ')));
  s.append(l,el('span','a',x.miss&&!x.a?'To be added':supInr(x.a)));
  const dl=el('dl'),li=(k,v)=>dl.append(el('dt','',k),el('dd','',v));
  if(x.c!==undefined)li('Suit',amt(x.c));if(x.h!==undefined&&(x.h===null||x.h>0))li('Shipping',amt(x.h));
  if(e.t)li('Tracking no.',e.t);
  d.append(s,dl);return d}
function group(t,sum,l){const g=el('section','list'),h=el('h2','head');h.append(el('span','',t),el('span','',sum));g.append(h,...l);return g}
function draw(){
  const w=$('q').value.trim().toLowerCase().split(/\s+/).filter(Boolean),hit=e=>{const t=(e.n+' '+e.s+' '+e.t+' '+supDay(e.d,today())).toLowerCase();return w.every(x=>t.includes(x))};
  const sort=l=>l.slice().sort((a,b)=>(b.e||b).d.localeCompare((a.e||a).d)),sum=l=>supInr(l.reduce((a,x)=>a+Math.round(x.a*100),0)/100),out=$('out'),n=k=>k+(k===1?' suit':' suits'),pcs=l=>l.reduce((a,x)=>a+x.e.q,0);
  out.textContent='';
  for(const k of['due','paid'])$('t-'+k).setAttribute('aria-pressed',String(tab===k));
  if(tab==='due'){const l=sort(D.due.filter(x=>hit(x.e)));if(l.length)out.append(group(n(pcs(l))+' to be paid',sum(l),l.map(row)))}
  else D.groups.forEach(g=>{const l=sort(g.l.filter(x=>hit(x.e)));if(l.length)out.append(group(supOn(g.on,today()),sum(l),l.map(row)))});
  if(!out.firstChild)out.append(el('p','none',w.length?'Nothing found.':tab==='due'?'Nothing is left to be paid.':'Nothing paid yet.'));
  const b=sort(D.back.filter(hit));
  if(b.length&&tab==='due')out.append(group('Returned or cancelled','',b.map(e=>{const r=el('div','bk'),l=el('span'),a=el('span','a',e.r==='none'?'':e.o?supInr(e.o):'');l.append(el('b','',e.s+(e.q>1?' × '+e.q:'')),el('small','',[supDay(e.d,today()),e.n,supBack(e)].filter(Boolean).join(' · ')));r.append(l,a);return r})));
}
function clean(d){ // only what the page expects, in the shape it expects
  const num=v=>v===null?null:typeof v==='number'&&isFinite(v)&&v>=0?v:0;
  return(Array.isArray(d.l)?d.l:[]).filter(e=>e&&typeof e==='object').map(e=>({d:str(e.d),n:str(e.n),s:str(e.s)||'Suit',q:Number.isInteger(e.q)&&e.q>0?e.q:1,c:num(e.c),h:num(e.h),cp:str(e.cp),hp:str(e.hp),t:str(e.t),r:['none','due','got'].includes(e.r)?e.r:'',o:num(e.o)||0}))}
function render(d){
  D=supCalc(clean(d));const n=l=>l.reduce((a,x)=>a+x.e.q,0);
  $('title').textContent=str(d.name)||'Your account';$('sum').hidden=$('body').hidden=false;$('msg').textContent='';
  $('due').textContent=supInr(D.dueSum);$('tot').textContent=supInr(D.total);$('paid').textContent=supInr(D.paidSum);$('cnt').textContent=D.suits;
  $('miss').textContent=D.miss?D.miss+(D.miss===1?' suit has':' suits have')+' an amount still to be added.':'';
  $('t-due').textContent='To be paid ('+n(D.due)+')';$('t-paid').textContent='Paid ('+[...new Set(D.paid.map(x=>x.e))].reduce((a,e)=>a+e.q,0)+')';
  const at=new Date(str(d.at));$('at').textContent=isNaN(at)?'':'Updated '+at.toLocaleString('en-IN',{timeZone:'Asia/Kolkata',day:'numeric',month:'short',hour:'numeric',minute:'2-digit',hour12:true});
  draw()}
for(const k of['due','paid'])$('t-'+k).onclick=()=>{tab=k;draw()};
$('q').oninput=draw;
function load(){
  const key=location.search.slice(1).split('&')[0];$('again').hidden=true;
  const say=(h,t,r)=>{$('title').textContent=h;$('msg').textContent=t||'';$('again').hidden=!r};
  if(!/^[A-Za-z0-9_-]{1,40}\.[a-f0-9]{16}$/.test(key)){say('We could not find this account','Please open the full link from your WhatsApp message.');return}
  say('Opening your account…');
  const cb='_vs'+Date.now()+Math.floor(Math.random()*1e6),s=document.createElement('script');let over=false;
  const end=()=>{over=true;clearTimeout(tm);s.remove();setTimeout(()=>{delete window[cb]},60000)};
  const fail=()=>{if(over)return;end();say('We could not load this just now','Please check your internet and try again.',true)};
  const tm=setTimeout(fail,40000);
  window[cb]=d=>{if(over)return;end();
    if(d&&d.ok===true)render(d);
    else if(d&&d.state==='notfound')say('We could not find this account','Please ask Vismaad Creations for a new link.',true);
    else say('We could not load this just now','Please try again in a minute.',true)};
  s.onerror=fail;s.src=API+'?action=sup&k='+encodeURIComponent(key)+'&callback='+cb;document.head.append(s)}
$('again').onclick=load;load();
})();
