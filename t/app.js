// Vismaad Creations tracking page (v1.3.0). Everything from the sheet goes in as text, never as HTML.
(function(){
'use strict';
const API='https://script.google.com/macros/s/AKfycbwpfwN3NXnsxyOnYUyiMvEYCLJJaqzFqzuIWMSJ2XLucP6LEHZ4nLhGuuew2HtDmEIgbQ/exec';
const $=id=>document.getElementById(id),str=v=>typeof v==='string'?v:'';
function el(tag,cls,text){const e=document.createElement(tag);if(cls)e.className=cls;if(text!==undefined)e.textContent=text;return e}
const M=['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
const ymd=v=>/^\d{4}-\d{2}-\d{2}$/.test(v)?v:'';
const day=(v,yr)=>ymd(v)?+v.slice(8)+' '+M[+v.slice(5,7)-1]+(yr?' '+v.slice(0,4):''):'';
function when(iso){const t=Date.parse(iso);if(isNaN(t))return'';const d=new Date(t+330*6e4).toISOString(),h=+d.slice(11,13);return day(d.slice(0,10))+', '+(h%12||12)+':'+d.slice(14,16)+(h<12?' am':' pm')} // Indian time on every phone
const addDays=(v,n)=>{const d=new Date(v+'T12:00:00Z');d.setUTCDate(d.getUTCDate()+n);return d.toISOString().slice(0,10)};
const todayIst=()=>new Date(Date.now()+330*6e4).toISOString().slice(0,10);

// Same rules as detectCourier and DELIVERY_WINDOW_DAYS in the app
const COURIER={
  indiapost:{name:'India Post',days:[4,9],url:()=>'https://www.indiapost.gov.in/'},
  dtdc:{name:'DTDC',days:[2,5],url:n=>'https://www.dtdc.in/tracking.asp?TrkType=consignment&strCnno='+encodeURIComponent(n)},
  bluedart:{name:'Blue Dart',days:[2,5],url:n=>'https://www.bluedart.com/tracking?handler=tnt&action=awbview&parcelid='+encodeURIComponent(n)},
  other:{name:'Courier',days:[3,8],url:null}};
function courier(no,via,bill){
  const c=/^[A-Z]{2}\d{8,9}[A-Z]{2}$/.test(no)?'indiapost':/^([A-Z]{1,2}\d{8}|\d[A-Z]\d{8,10})$/.test(no)?'dtdc':/^\d{10,11}$/.test(no)?'bluedart':via||bill;
  return Object.prototype.hasOwnProperty.call(COURIER,c)?COURIER[c]:COURIER.other}

const isDelivered=p=>/^delivered$/i.test(str(p.status).trim());
const words=v=>str(v).toLowerCase().split(/[^a-z]+/).filter(w=>w.length>3&&!/^(post|office|branch|city|sorting|hub|parcel|head)$/.test(w));
// 0 booked, 1 on the way, 2 in the customer's city, 3 delivered
function stage(p){
  if(isDelivered(p))return 3;
  const l=p.scans[p.scans.length-1];
  if(/out for delivery/i.test(p.status+' '+(l?l[1]:'')))return 2;
  if(!l)return /transit/i.test(p.status)?1:0;
  if(words(p.to).some(w=>words(l[2]).includes(w)))return 2;
  return /book|accept|pending|info/i.test(l[1])&&p.scans.length<2?0:1}
// Plain words for a courier's scan; the same rules as vcSay, vcPlace and vcOffice in the app. Unknown words stay as the courier wrote them.
const place=v=>{const s=str(v).trim().replace(/^(?:Nodal )?Delivery Cent(?:re|er)\s+(?=\S)/i,''),m=s.match(/^MA\s+(\S.*?)\s+RMS\s+SET\s+\d+$/i);if(m)return m[1].toLowerCase().replace(/(^|\s)\S/g,c=>c.toUpperCase());return s.replace(/(?:\s+(?:H\.?O|S\.?O|B\.?O|G\.?P\.?O|RMS|NSH|ICH|PH|SPC|BPC|RS TMO|TMO)\.?)+$/i,'')||s};
// With the kind of office, so that two offices of one town do not read as the same place
const office=v=>{const s=str(v).trim(),at=place(v),k=at&&at!==s?s.match(/\s(?:(H\.?O|S\.?O|B\.?O|G\.?P\.?O)|PH|NSH|ICH)\.?$/i):null;return!k||/(?:post office|sorting cent(?:re|er))$/i.test(at)?at:at+(k[1]?' post office':' sorting centre')};
const SAY=new Map([['dispatched',['Left','On the way']],['despatched',['Left','On the way']],['received',['Reached','Reached a post office']],['arrived',['Reached','Reached a post office']],['booked',['Posted from','Posted']],['bagged',['Packed at','Packed to go']],['delivered',['Delivered in','Delivered']],['out for delivery',['Out for delivery in','Out for delivery']],['taken out for delivery',['Out for delivery in','Out for delivery']],['bag received',['Reached','Reached a post office']],['received at destination',['Reached','Reached a post office']],['bag dispatched',['Left','On the way']]]);
const say=(e,p)=>{const t=str(e).trim(),w=SAY.get(t.toLowerCase().replace(/^item\s+/,'').replace(/^delivered\s*\(addressee\)$/,'delivered')),at=w&&!/ in$/.test(w[0])?office(p):place(p);return w?(at?w[0]+' '+at:w[1]):[t,at].filter(Boolean).join(', ')};
const HEAD=['Posted','On the way','In your city','Delivered'];

function clean(d){
  const list=Array.isArray(d.parcels)?d.parcels.filter(p=>p&&typeof p==='object'&&/^[A-Z0-9-]{5,30}$/.test(str(p.no))):[];
  return{name:str(d.name),sent:ymd(str(d.sent)),via:str(d.via),manual:d.manual===true,manualOn:ymd(str(d.manualOn)),parcels:list.map(p=>({
    no:p.no,via:str(p.via),status:str(p.status),booked:ymd(str(p.booked)),from:str(p.from),to:str(p.to),delivered:ymd(str(p.delivered)),updated:str(p.updated),
    start:str(p.start),pin:str(p.pin),days:Array.isArray(p.days)&&p.days.length===2&&p.days.every(n=>Number.isInteger(n)&&n>0&&n<=61)&&p.days[0]<=p.days[1]?p.days:null,
    scans:(Array.isArray(p.scans)?p.scans:[]).filter(x=>Array.isArray(x)&&!isNaN(Date.parse(x[0]))&&x[1]).map(x=>[String(x[0]),String(x[1]),str(x[2])])}))}}

let maps=[];
function parcelCard(p,i,many,bill){
  const c=courier(p.no,p.via,bill.via),st=bill.manual?3:stage(p),l=p.scans[p.scans.length-1],card=el('section','card');
  if(many)card.append(el('div','s','Parcel '+(i+1)+' of '+many));
  const from=p.booked||bill.sent;
  if(st<3&&from){const w=p.days||c.days,a=addDays(from,w[0]),b=addDays(from,w[1]); // days: worked out in the app from past parcels, the same as in the WhatsApp message
    if(b>=todayIst())card.append(el('div','eta',a<=todayIst()?'Expected by '+day(b,true):'Expected between '+(a.slice(0,7)===b.slice(0,7)?+a.slice(8):day(a,a.slice(0,4)!==b.slice(0,4)))+' and '+day(b,true)))}
  card.append(el('div','big',st===3?'Delivered':l?say(l[1],l[2]):HEAD[st]));
  if(st===3){const on=p.delivered||bill.manualOn;if(on)card.append(el('div','','On '+day(on,true)))}
  else if(l)card.append(el('div','',when(l[0])));
  const ol=el('ol','steps');['Posted','On the way','Your city','Delivered'].forEach((t,k)=>{const li=el('li',k<=st?'on':'',t);if(k===st)li.setAttribute('aria-current','step');ol.append(li)});card.append(ol);
  const box=el('section','card'),no=el('div','no');no.append(el('span','s',c.name+' · '+p.no));
  const cp=el('button','copy','Copy number');cp.type='button';cp.onclick=()=>{const ok=()=>{cp.textContent='Copied';setTimeout(()=>{cp.textContent='Copy number'},2000)},bad=()=>{cp.textContent='Press and hold the number'};try{navigator.clipboard.writeText(p.no).then(ok,bad)}catch(e){bad()}};no.append(cp);box.append(no);
  const row=(a,b,t)=>{const r=el('div','scan'),x=el('div');x.append(el('b','',a));if(b)x.append(el('span','s',b));r.append(x,el('span','s',t));box.append(r)};
  p.scans.slice().reverse().forEach(x=>row(say(x[1],x[2]),'',when(x[0])));
  if(p.booked&&!p.scans.some(x=>/book/i.test(x[1])))row('Posted with '+c.name,p.from?'From '+office(p.from):'',day(p.booked));
  if(!p.scans.length&&!p.booked)box.append(el('p','s','The first scan will show here once '+c.name+' records it.'));
  if(p.updated&&when(p.updated))box.append(el('p','s','Last updated '+when(p.updated)));
  if(c.url&&st<3){const a=el('a','btn','Check '+c.name+' for the latest');a.href=c.url(p.no);a.target='_blank';a.rel='noopener noreferrer';box.append(a)}
  const map=el('section','card mapc');map.hidden=true;maps.push([map,Object.assign({stage:st},p)]);
  return[card,map,box]}

function render(d){
  maps=[];
  const b=clean(d),out=$('out');out.textContent='';
  const st=b.parcels.map(p=>b.manual?3:stage(p)),all=st.length?st.every(x=>x===3):b.manual,hi=b.name?b.name+', your':'Your';
  $('title').textContent=all?hi+' suit has arrived':st.includes(3)?hi+' suits are arriving':b.parcels.length?hi+' suit is on its way':hi+' suit is being packed';
  if(!b.parcels.length&&!all)message('Your tracking number will show here shortly. Please open this link again in a little while.');
  b.parcels.forEach((p,i)=>out.append(...parcelCard(p,i,b.parcels.length>1?b.parcels.length:0,b)));
  showMaps();
  const f=el('section','card film');f.append(el('b','','Please film the parcel being opened.'),el('div','','We need the video to help with a refund or exchange.'));if(b.parcels.length)out.append(f);
  const p=b.parcels[0];show3d({name:b.name,city:p?p.to:'',no:p?p.no:'',done:all})}
function message(t,retry){const c=el('section','card');c.append(el('p','',t));if(retry){const x=el('button','btn','Try again');x.type='button';x.style.cssText='width:100%;border:0';x.onclick=load;c.append(x)}$('out').append(c)}

// The map comes after the words, and without it the page is as before
function showMaps(){
  const list=maps;if(!list.some(m=>m[1].pin||m[1].to))return;
  script('map.js?v=1.0.0').then(()=>script('journey.js?v=1.0.0')).then(()=>list.forEach(([card,o])=>{
    try{const v=window.VJourney.draw(o);if(v){card.append(v);card.hidden=false}}catch(e){}})).catch(()=>{})}
function script(src){return new Promise((ok,no)=>{const s=document.createElement('script');s.src=src;s.onload=ok;s.onerror=no;document.head.append(s)})}
let shown=false;
function show3d(o){
  if(shown)return;shown=true;
  try{const c=document.createElement('canvas');if(!(c.getContext('webgl2')||c.getContext('webgl')))return}catch(e){return}
  const st=$('stage');
  script('../assets/lib/three-0.158.0.min.js').then(()=>script('parcel3d.js')).then(()=>{
    const c=el('canvas');c.setAttribute('role','img');c.setAttribute('aria-label','Your parcel. Swipe to turn it.');st.append(c);st.classList.add('live');
    const back=()=>{c.remove();st.classList.remove('live')};
    try{window.parcelBox=window.ParcelBox.start(Object.assign({canvas:c,onFail:back},o))}catch(e){back()}
  }).catch(()=>{})}

function load(){
  let k=location.search.slice(1).split('&')[0];$('out').textContent='';
  const bad=(h,t,r)=>{$('title').textContent=h;message(t,r)};
  const signed=/^[A-Za-z0-9_-]{1,40}\.[a-f0-9]{16}$/.test(k);
  if(!signed)k=k.toLowerCase().replace(/[=.,!]+$/,''); // a name typed by hand, or with a full stop after it
  if(!signed&&!/^[a-z]{1,20}([1-9]\d{0,3})?$/.test(k)){bad('We could not find this parcel','Please open the full link from your WhatsApp message. If it still does not open, reply to us there.');return}
  $('title').textContent='Finding your parcel…';
  const cb='_vt'+Date.now()+Math.floor(Math.random()*1e6),s=document.createElement('script');let over=false;
  const end=()=>{over=true;clearTimeout(tm);s.remove();setTimeout(()=>{delete window[cb]},60000)};
  const fail=()=>{if(over)return;end();bad('We could not load this just now','Please check your internet and try again.',true)};
  const tm=setTimeout(fail,25000);
  window[cb]=d=>{if(over)return;end();
    if(d&&d.ok===true){render(d);return}
    if(d&&d.state==='closed')bad('This order is no longer active','Please message us on WhatsApp if you have a question about it.');
    else if(d&&d.state==='notfound')bad('We could not find this parcel','If the link is new, please try again in a few minutes. Otherwise reply to us on WhatsApp.',true);
    else bad('We could not load this just now','Please try again in a minute.',true)};
  s.onerror=fail;s.src=API+'?action=track&k='+encodeURIComponent(k)+'&callback='+cb;document.head.append(s)}
load();
})();
