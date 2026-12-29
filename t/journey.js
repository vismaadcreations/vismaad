// Vismaad Creations journey map (v1.0.0): from the town a parcel left to the customer's city, with its last known place.
// Drawn here from map.js. No map service is used and nothing is sent anywhere. All text goes in as text.
(function(){
'use strict';
const NS='http://www.w3.org/2000/svg',has=(o,k)=>Object.prototype.hasOwnProperty.call(o,k);
let D=null;
function data(){
  if(D)return D;
  const M=window.VMAP,names={},pins={};
  M.names.split('|').forEach(r=>{const a=r.split(',');names[a[0]]=[+a[1],+a[2]]});
  M.pins.split('|').forEach(r=>{const a=r.split(',');pins[a[0]]={p:[+a[1],+a[2]],n:M.towns[+a[3]]||'Your city'}});
  return D={names,pins,land:M.land}}
const key=v=>v.toLowerCase().replace(/[^a-z]/g,'');
const HUB=/\b(idc|ndc|ph|nsh|ich|rms|rs|tmo|ho|h\.o|gpo|cent(?:re|er)|hub|city|kty)\b/i;
const FILL=/\b(nodal|delivery|national|cent(?:re|er)|transshipment|parcel|hub|sorting|sector|idc|ndc|dc|ph|nsh|ich|rs|tmo|rms|spc|bpc|kty|city|town|cantt|ho|so|bo|gpo|h\.o|s\.o|b\.o)\b\.?/gi;
// A town from a courier's place name. A part of a name counts only for a hub, so "Pali Pahari BO" is not Pali.
function town(v){
  const N=data().names,s=String(v||'').slice(0,80).replace(/\(.*?\)|\d/g,' ');
  if(/govt\.? printing press/i.test(s))return{p:N.patiala,n:'Patiala'};
  const w=s.replace(FILL,' ').split(/[\s,.\-]+/).filter(Boolean).slice(0,8),nice=a=>a.map(x=>x.length>3&&x===x.toUpperCase()?x[0]+x.slice(1).toLowerCase():x).join(' ');
  const hit=a=>{const k=key(a.join(''));return k.length>3&&has(N,k)?{p:N[k],n:nice(a)}:null};
  if(!w.length)return null;
  const all=hit(w);if(all||!HUB.test(s))return all;
  for(let n=w.length-1;n>0;n--)for(let i=w.length-n;i>=0;i--){const f=hit(w.slice(i,i+n));if(f)return f}
  return null}
const dist=(a,b)=>Math.hypot(a[0]-b[0],a[1]-b[1]);
// Where to draw. null = not enough is known, so no map.
function plan(o){
  const a=town(o.from)||town(o.start),pin=/^\d{4}$/.test(o.pin||'')&&has(data().pins,o.pin)?data().pins[o.pin]:null;let b=pin||town(o.to);
  if(!a||!b)return null;
  if(b.n===a.n&&dist(a.p,b.p)>=2.5)b={p:b.p,n:'Your city'}; // another town of the same district
  const way=[];let at=null,lost=false;
  (o.scans||[]).forEach(x=>{
    if(/book/i.test(x[1])||!x[2])return;
    const t=town(x[2]);
    if(!t||dist(a.p,t.p)+dist(t.p,b.p)>dist(a.p,b.p)*1.6+70){lost=true;return} // a town of the same name far off the way
    at=t;lost=false;if(dist(way.length?way[way.length-1]:a.p,t.p)>1.2)way.push(t.p)});
  let here=o.stage>=2?b:at||a;
  if(o.stage<2&&lost){const l=at||a;here={p:[(l.p[0]+b.p[0])/2,(l.p[1]+b.p[1])/2],n:'On the way'}}
  return{a,b,way,here,done:o.stage===3,near:dist(a.p,b.p)<2.5}}
function s(t,a,x){const e=document.createElementNS(NS,t);for(const k in a)e.setAttribute(k,a[k]);if(x!==undefined)e.textContent=x;return e}
function draw(o){
  const P=plan(o);if(!P)return null;
  const A=P.a.p,B=P.b.p,h=P.here.p,W=360,H=Math.abs(A[1]-B[1])>90?330:250,pts=P.near?[B]:[A,B,h,...P.way],xs=pts.map(p=>p[0]),ys=pts.map(p=>p[1]);
  const x0=Math.min(...xs),x1=Math.max(...xs),y0=Math.min(...ys),y1=Math.max(...ys);
  const k=Math.min((W-120)/Math.max(x1-x0,1),(H-110)/Math.max(y1-y0,1),11),cx=(x0+x1)/2,cy=(y0+y1)/2;
  const X=p=>(p[0]-cx)*k+W/2,Y=p=>(p[1]-cy)*k+H/2+4,far=(p,q)=>Math.hypot(X(p)-X(q),Y(p)-Y(q))>6;
  const v=s('svg',{viewBox:'0 0 '+W+' '+H,class:'jmap',role:'img'});
  v.append(s('title',{},P.done?'Delivered in '+P.b.n:'From '+P.a.n+' to '+P.b.n+'. Last known place: '+P.here.n));
  const g=s('g',{transform:'translate('+(W/2-cx*k)+' '+(H/2+4-cy*k)+') scale('+k+')'});
  data().land.forEach(d=>g.append(s('path',{d,class:'land'})));v.append(g);
  const label=(p,t,now,dy,side)=>{
    t=t.length>24?t.slice(0,23)+'…':t;const w=t.length*7.7+18,x=Math.max(w/2+4,Math.min(W-w/2-4,X(p)+(side?side*(w/2+14):0))),y=Math.max(16,Math.min(H-16,Y(p)+dy));
    const e=s('g',{class:now?'lb now':'lb'});e.append(s('rect',{x:x-w/2,y:y-12,width:w,height:24,rx:12}),s('text',{x,y:y+4.5,'text-anchor':'middle'},t));return e};
  const arc=(p,q)=>{const a=[X(p),Y(p)],b=[X(q),Y(q)],d=Math.hypot(b[0]-a[0],b[1]-a[1]),n=Math.min(d*.16,34)*(b[0]>=a[0]?1:-1);return'M'+a+'Q'+[(a[0]+b[0])/2+(b[1]-a[1])/d*n,(a[1]+b[1])/2-(b[0]-a[0])/d*n]+' '+b};
  const box=()=>{const e=s('g',{transform:'translate('+X(h)+' '+Y(h)+')'});
    if(!P.done)e.append(s('circle',{r:26,class:'halo'}));e.append(s('circle',{r:17,class:'disc'}),P.done?s('path',{d:'M-7 0l5 5 9-10',class:'tick'}):s('path',{d:'M-8-4.5L0-8.5l8 4v9L0 8.5l-8-4zM-8-4.5L0-.5l8-4M0-.5v9M-4-6.5l8 4',class:'bx'}));return e};
  if(P.near){v.append(s('circle',{cx:X(B),cy:Y(B),r:46,class:'ring'}),box(),label(h,(P.done?'Delivered in ':'In ')+P.b.n,1,64))}
  else{
    if(far(h,B))v.append(s('path',{d:arc(h,B),class:'todo'}));
    let l=A;const gone=P.way.slice();if(far(gone.length?gone[gone.length-1]:A,h))gone.push(h);
    gone.forEach(p=>{if(far(l,p)){v.append(s('path',{d:arc(l,p),class:'went'}));l=p}});
    gone.slice(0,-1).forEach(p=>v.append(s('circle',{cx:X(p),cy:Y(p),r:3.5,class:'stop'})));
    const hA=!far(A,h),hB=!far(B,h),up=Y(A)<Y(B),close=p=>Math.hypot(X(p)-X(h),Y(p)-Y(h))<62,side=p=>X(p)>=X(h)?1:-1;
    if(!hA)v.append(s('circle',{cx:X(A),cy:Y(A),r:6,class:'a'}));
    if(!hB)v.append(s('path',{d:'M'+X(B)+' '+Y(B)+'c-3-7-9-10-9-17a9 9 0 0 1 18 0c0 7-6 10-9 17z',class:'b'}),s('circle',{cx:X(B),cy:Y(B)-17,r:3.2,class:'bi'}));
    v.append(box());
    v.append(!hA&&close(A)?label(A,P.a.n,0,0,side(A)):label(A,P.a.n,hA,up?(hA?-32:-20):(hA?34:22)));
    v.append(!hB&&close(B)?label(B,P.b.n,0,-12,side(B)):label(B,P.b.n,hB,up?(hB?34:18):(hB?-32:-40)));
    if(!hA&&!hB)v.append(label(h,P.here.n,1,Math.abs(Y(h)-H)<50?-32:34))}
  v.append(s('text',{x:W-6,y:H-5,'text-anchor':'end',class:'by'},'Map: MapSVG'));
  return v}
// The look travels with this file, so a page saved on a phone before this version still shows the map properly
const st=document.createElement('style');
st.textContent=".mapc{padding:8px}.jmap{display:block;width:100%;height:auto;border-radius:12px;background:#efece6}.jmap .land{fill:#fbf3e4;stroke:#d9c6a3;stroke-width:1.1;vector-effect:non-scaling-stroke}.jmap .ring{fill:none;stroke:#c9933a;stroke-opacity:.4;stroke-width:1.5}.jmap .todo{fill:none;stroke:#8a7452;stroke-width:2.5;stroke-dasharray:1 7;stroke-linecap:round}.jmap .went{fill:none;stroke:#c9933a;stroke-width:4;stroke-linecap:round}.jmap .stop{fill:#fff;stroke:#c9933a;stroke-width:2}.jmap .a{fill:#0f4f5a;stroke:#fff;stroke-width:2}.jmap .b{fill:#5c3d1e;stroke:#fff;stroke-width:1.5}.jmap .bi{fill:#fff}.jmap .disc{fill:#5c3d1e;stroke:#fff;stroke-width:2.5}.jmap .halo{fill:#c9933a;opacity:.3}.jmap .bx,.jmap .tick{fill:none;stroke:#fff3df;stroke-width:1.5;stroke-linejoin:round;stroke-linecap:round}.jmap .tick{stroke-width:3}.jmap text{font:600 13px 'DM Sans',system-ui,sans-serif;fill:#5c3d1e}.jmap .lb rect{fill:#fff;fill-opacity:.93}.jmap .now rect{fill:#5c3d1e;fill-opacity:1}.jmap .now text{fill:#fff}.jmap .by{font-size:10px;font-weight:400;fill:#6b5b48}";
document.head.append(st);
window.VJourney={draw,plan,town};
})();
