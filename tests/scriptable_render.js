// Renders the Scriptable widget script in real Chromium at the iPhone's real widget size, with Scriptable's
// layout rules (stacks = flex rows/columns, spacers, fixed image sizes), so that sizes, overflow and alignment can be
// checked and photographed. Light or dark mode. Reports any part that sticks out of the widget's content area.
const {chromium}=require('/opt/node22/lib/node_modules/playwright');
const fs=require('fs'),path=require('path');
const FONTCSS=fs.readFileSync(path.join(__dirname,'widget_fonts.css'),'utf8');
const LOGO='data:image/png;base64,'+fs.readFileSync(path.join(__dirname,'..','icon-192.png')).toString('base64');
const FAKE=String.raw`
window.__out={requests:[],files:{}};
const DARK=!!window.__dark;
function colorCss(c){if(!c)return'';if(c.light||c.dark)c=DARK?c.dark:c.light;const h=c.hex.replace('#','');const a=c.alpha==null?1:c.alpha;
  const r=parseInt(h.slice(0,2),16),g=parseInt(h.slice(2,4),16),b=parseInt(h.slice(4,6),16);return 'rgba('+r+','+g+','+b+','+a+')';}
function Color(hex,alpha){return{hex:hex,alpha:alpha==null?1:alpha};}
Color.dynamic=(l,d)=>({light:l,dark:d});Color.white=()=>Color('#FFFFFF');Color.black=()=>Color('#000000');Color.clear=()=>Color('#000000',0);
function fontCss(f){if(!f)return'400 12px Inter';const n=f.name||'';let fam='Inter',wt=f.b?700:(f.m?500:400);
  if(/Didot/.test(n))fam='"Bodoni Moda"';else if(/Avenir/.test(n))fam='Mulish';if(/DemiBold/.test(n))wt=600;if(/Medium/.test(n))wt=500;if(/AvenirNext-Bold/.test(n))wt=700;
  return wt+' '+f.n+'px '+fam;}
function Font(name,n){return{name:name,n:n};}
Object.assign(Font,{lightSystemFont:n=>({n}),systemFont:n=>({n}),mediumSystemFont:n=>({n,m:1}),boldSystemFont:n=>({n,b:1}),semiboldSystemFont:n=>({n,b:1}),heavySystemFont:n=>({n,b:1})});
function Size(w,h){return{w:w,h:h};}function Point(x,y){return{x:x,y:y};}function Rect(x,y,w,h){return{x:x,y:y,w:w,h:h};}
class Path{constructor(){this.ops=[];}move(p){this.ops.push(['m',p]);}addLine(p){this.ops.push(['l',p]);}addRoundedRect(r,a,b){this.ops.push(['rr',r,a,b]);}addRect(r){this.ops.push(['rr',r,0,0]);}addEllipse(r){this.ops.push(['e',r]);}}
class DrawContext{constructor(){this.size=Size(10,10);this.opaque=true;this.respectScreenScale=false;this.q=[];this.fill=null;this.stroke=null;this.lw=1;this.font=null;this.tc=null;this.align='left';}
  setFillColor(c){this.q.push(['fill',c]);}setStrokeColor(c){this.q.push(['stroke',c]);}setLineWidth(w){this.q.push(['lw',w]);}
  addPath(p){this.q.push(['path',p]);}fillPath(){this.q.push(['fillPath']);}strokePath(){this.q.push(['strokePath']);}fillEllipse(r){this.q.push(['ellipse',r]);}fillRect(r){this.q.push(['rect',r]);}
  setFont(f){this.q.push(['font',f]);}setTextColor(c){this.q.push(['tc',c]);}setTextAlignedCenter(){this.q.push(['align','center']);}setTextAlignedLeft(){this.q.push(['align','left']);}setTextAlignedRight(){this.q.push(['align','right']);}
  drawTextInRect(t,r){this.q.push(['text',String(t),r]);}
  getImage(){const S=3,cv=document.createElement('canvas');cv.width=this.size.w*S;cv.height=this.size.h*S;const g=cv.getContext('2d');g.scale(S,S);let cur=null,align='left';
    for(const o of this.q){const k=o[0];
      if(k==='fill')g.fillStyle=colorCss(o[1]);else if(k==='stroke')g.strokeStyle=colorCss(o[1]);else if(k==='lw')g.lineWidth=o[1];
      else if(k==='path'){cur=o[1];}
      else if(k==='fillPath'||k==='strokePath'){g.beginPath();for(const p of cur.ops){if(p[0]==='m')g.moveTo(p[1].x,p[1].y);else if(p[0]==='l')g.lineTo(p[1].x,p[1].y);
          else if(p[0]==='rr'){const r=p[1];g.roundRect(r.x,r.y,r.w,r.h,Math.min(p[2],r.w/2,r.h/2));}else if(p[0]==='e'){const r=p[1];g.ellipse(r.x+r.w/2,r.y+r.h/2,r.w/2,r.h/2,0,0,7);}}
        if(k==='fillPath')g.fill();else g.stroke();}
      else if(k==='ellipse'){const r=o[1];g.beginPath();g.ellipse(r.x+r.w/2,r.y+r.h/2,r.w/2,r.h/2,0,0,7);g.fill();}
      else if(k==='rect'){const r=o[1];g.fillRect(r.x,r.y,r.w,r.h);}
      else if(k==='font')g.font=fontCss(o[1]);else if(k==='tc')g.fillStyle=colorCss(o[1]);else if(k==='align')align=o[1];
      else if(k==='text'){const r=o[2];g.textBaseline='top';g.textAlign=align;g.fillText(o[1],align==='center'?r.x+r.w/2:align==='right'?r.x+r.w:r.x,r.y);}}
    return{kind:'canvas',url:cv.toDataURL()};}}
const SFSymbol={named:n=>({image:{kind:'sf',name:n},applyFont(){},applyMediumWeight(){}})};
const SFG={indianrupeesign:'₹',hourglass:'⧗',shippingbox:'▣',envelope:'✉',sparkles:'✦'};
function mkText(parent,t){const e=document.createElement('div');e.className='t';e.textContent=t;parent.el.appendChild(e);
  const o={el:e,set font(f){e.style.font=fontCss(f);e.style.lineHeight=/Didot/.test(f.name||'')?'1.3':/Avenir/.test(f.name||'')?'1.37':'1.2';},set textColor(c){e.style.color=colorCss(c);},set lineLimit(n){e.style.whiteSpace=n===1?'nowrap':'normal';if(n>1){e.style.display='-webkit-box';e.style.webkitLineClamp=n;e.style.webkitBoxOrient='vertical';e.style.overflow='hidden';}},
    minimumScaleFactor:1,leftAlignText(){},centerAlignText(){e.style.textAlign='center';},rightAlignText(){e.style.textAlign='right';}};o.lineLimit=0;return o;}
function mkImg(parent,img){let e;if(img&&img.kind==='sf'){e=document.createElement('div');e.className='sf';e.textContent=SFG[img.name]||'•';}else{e=document.createElement('img');e.src=img&&img.url?img.url:'';}
  e.style.flex='none';parent.el.appendChild(e);
  return{el:e,set imageSize(s){e.style.width=s.w+'px';e.style.height=s.h+'px';},set tintColor(c){e.style.color=colorCss(c);},set cornerRadius(r){e.style.borderRadius=r+'px';},applyFittingContentMode(){},centerAlignImage(){}};}
function spacer(parent,n){const e=document.createElement('div');e.className='sp';if(n==null)e.style.flex='1 1 0';else{e.style.flex='0 0 '+n+'px';}parent.el.appendChild(e);}
function mkStack(parent){const e=document.createElement('div');e.className='st';parent.el.appendChild(e);
  const s={el:e,addText:t=>mkText(s,t),addStack:()=>mkStack(s),addImage:i=>mkImg(s,i),addSpacer:n=>spacer(s,n),
    layoutHorizontally(){e.style.flexDirection='row';},layoutVertically(){e.style.flexDirection='column';e.style.alignItems='flex-start';},
    centerAlignContent(){e.style.alignItems='center';},topAlignContent(){e.style.alignItems='flex-start';},bottomAlignContent(){e.style.alignItems='flex-end';},
    setPadding(a,b,c,d){e.style.padding=a+'px '+d+'px '+c+'px '+b+'px';},
    set size(z){if(z.w>0){e.style.width=z.w+'px';e.style.flex='none';}if(z.h>0)e.style.height=z.h+'px';},
    set backgroundColor(c){e.style.background=colorCss(c);},set cornerRadius(r){e.style.borderRadius=r+'px';},set url(u){e.dataset.url=u;},spacing:0};
  return s;}
class ListWidget{constructor(){const e=document.getElementById('w');this.el=e;window.__out.widget=this;}
  addText(t){return mkText(this,t);}addStack(){return mkStack(this);}addImage(i){return mkImg(this,i);}addSpacer(n){spacer(this,n);}
  setPadding(a,b,c,d){this.el.style.padding=a+'px '+d+'px '+c+'px '+b+'px';}
  set backgroundColor(c){this.el.style.background=colorCss(c);}set backgroundGradient(g){this.el.style.background='linear-gradient(160deg,'+g.colors.map(colorCss).join(',')+')';}set url(u){this.el.dataset.url=u;}set refreshAfterDate(d){}
  presentMedium(){}presentSmall(){}presentLarge(){}}
class Request{constructor(u){this.url=u;window.__out.requests.push(u);}async loadJSON(){return JSON.parse(JSON.stringify(window.__answer));}async loadImage(){return{kind:'img',url:window.__logo};}}
const __fm={documentsDirectory:()=>'/d',joinPath:(a,b)=>a+'/'+b,fileExists:p=>p in window.__out.files,readString:p=>window.__out.files[p],writeString:(p,s)=>{window.__out.files[p]=s;},writeImage(p,i){window.__out.files[p]=i;},readImage:p=>window.__out.files[p]};
const FileManager={local:()=>__fm,iCloud:()=>__fm};
const Device={screenSize:()=>window.__screen,isUsingDarkAppearance:()=>DARK};
const Script={setWidget(){window.__out.set=true;},complete(){window.__out.done=true;}};
class LinearGradient{constructor(){this.colors=[];}}
Object.assign(window,{LinearGradient,Color,Font,Size,Point,Rect,Path,DrawContext,SFSymbol,ListWidget,Request,FileManager,Device,Script});
`;
// family sizes (points) per screen, from Apple's widget size table
const SIZES={'414x896':[169,360,169,379],'440x956':[170,364,170,382],'320x568':[141,292,141,311],'402x874':[162,346,162,362],'430x932':[170,364,170,382],'393x852':[158,338,158,354],'375x812':[155,329,155,345],'375x667':[148,321,148,324]};
async function renderWidget(script,{family='large',screen='393x852',answer,dark=false,scale=2,shot,now}={}){
  const [sw,sh]=screen.split('x').map(Number);const z=SIZES[screen];
  const W=family==='small'?z[0]:z[1],H=family==='small'?z[0]:family==='medium'?z[2]:z[3];
  const b=await chromium.launch();const p=await b.newPage({viewport:{width:W+40,height:H+40},deviceScaleFactor:scale});
  await p.setContent('<html><head><style>'+FONTCSS+'body{margin:0;padding:20px;background:'+(dark?'#000':'#cbbfb3')+'}'
    +'#w{width:'+W+'px;height:'+H+'px;box-sizing:border-box;border-radius:22px;overflow:hidden;display:flex;flex-direction:column;align-items:flex-start;justify-content:center;padding:16px;background:#fff;position:relative}'
    +'.st{display:flex;flex-direction:row;align-items:center;flex:none;box-sizing:border-box}.t{white-space:nowrap;flex:none;line-height:1.2}.sf{width:14px;height:14px;display:flex;align-items:center;justify-content:center;font:600 13px Inter;line-height:1}.sp{flex:1 1 0;min-width:0;min-height:0}'
    +'</style></head><body><div id="w"></div></body></html>');
  await p.evaluate(async()=>{await document.fonts.load('400 20px "Bodoni Moda"');await document.fonts.load('500 12px Mulish');await document.fonts.load('600 12px Mulish');await document.fonts.load('700 12px Mulish');});
  await p.evaluate(([fake,ans,logo,scr,dark,fam,now])=>{window.__answer=ans;window.__logo=logo;window.__screen={width:scr[0],height:scr[1]};window.__dark=dark;window.__fam=fam;window.__now=now;
    (0,eval)(fake);},[FAKE,answer,LOGO,[sw,sh],dark,family,now||Date.now()]);
  const res=await p.evaluate(async(code)=>{
    const config={runsInWidget:true,widgetFamily:window.__fam};
    const RD=Date,N=window.__now;class D extends RD{constructor(...a){super(...(a.length?a:[N]));}static now(){return N;}}
    const f=new Function('config','Date','return (async()=>{\n'+code+'\n})()');
    await f(config,D);
    await new Promise(r=>setTimeout(r,200));
    // SwiftUI: a stack holding a flexible spacer takes all the room along its own axis
    document.querySelectorAll('.st').forEach(st=>{if(![...st.children].some(c=>c.classList.contains('sp')&&c.style.flex.startsWith('1')))return;
      const row=getComputedStyle(st).flexDirection==='row',par=st.parentElement,prow=par.id==='w'?false:getComputedStyle(par).flexDirection==='row';
      if(row===prow)st.style.flex='1 1 auto';else st.style.alignSelf='stretch';});
    // anything outside the content box (widget minus padding)?
    const w=document.getElementById('w'),wr=w.getBoundingClientRect(),cs=getComputedStyle(w);
    const box={l:wr.left+parseFloat(cs.paddingLeft),r:wr.right-parseFloat(cs.paddingRight),t:wr.top+parseFloat(cs.paddingTop),b:wr.bottom-parseFloat(cs.paddingBottom)};
    const out=[];w.querySelectorAll('.t,img,.sf,.st').forEach(e=>{const r=e.getBoundingClientRect();if(r.width===0)return;
      if(r.left<box.l-0.5||r.right>box.r+0.5||r.top<box.t-0.5||r.bottom>box.b+0.5)out.push((e.textContent||e.tagName).slice(0,30)+' ['+Math.round(r.left-box.l)+','+Math.round(r.top-box.t)+' '+Math.round(r.width)+'x'+Math.round(r.height)+']');});
    // used height of content (sum of children) vs available
    const kids=[...w.children];const used=kids.reduce((s,k)=>s+(k.classList.contains('sp')&&k.style.flex.startsWith('1')?0:k.getBoundingClientRect().height),0);
    const rights=[...w.querySelectorAll('[data-url],.st')].map(e=>Math.round(e.getBoundingClientRect().right-box.l));
    return{overflow:out,used:Math.round(used),avail:Math.round(box.b-box.t),width:Math.round(box.r-box.l)};
  },script);
  if(shot)await p.locator('#w').screenshot({path:shot});
  await b.close();return res;
}
module.exports={renderWidget,SIZES};
