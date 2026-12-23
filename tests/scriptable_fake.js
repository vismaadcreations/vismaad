// A fake Scriptable (iPhone app) good enough to run the widget script in Node and read what it drew.
const vm=require('vm');
function runScript(code,{family='small',inWidget=true,answer,throwNet,cache,logoFails,now,screen}={}){
  const out={texts:[],widget:null,files:Object.assign({},cache||{}),requests:[],stacks:[],images:[],drawn:[],symbols:[]};
  const node=(parent)=>{const n={children:[],texts:[],url:null,parent};if(parent)parent.children.push(n);return n;};
  const mkText=(owner,t)=>{const o={text:String(t),font:null,textColor:null,lineLimit:0,minimumScaleFactor:1,owner,leftAlignText(){},rightAlignText(){},centerAlignText(){}};out.texts.push(o);owner.texts.push(o);return o;};
  const mkImg=(owner,img)=>{const o={image:img,imageSize:null,tintColor:null,cornerRadius:0,owner,applyFittingContentMode(){},applyFillingContentMode(){},centerAlignImage(){},leftAlignImage(){},rightAlignImage(){}};out.images.push(o);return o;};
  const mkStack=(parent)=>{const n=node(parent);out.stacks.push(n);Object.assign(n,{addText:t=>mkText(n,t),addStack:()=>mkStack(n),addImage:i=>mkImg(n,i),addSpacer(){},layoutHorizontally(){},layoutVertically(){},centerAlignContent(){},topAlignContent(){},bottomAlignContent(){},setPadding(){},spacing:0,size:null,backgroundColor:null,backgroundGradient:null,cornerRadius:0,borderWidth:0,borderColor:null});return n;};
  class ListWidget{constructor(){out.widget=this;Object.assign(this,node(null));this.url=null;this.refreshAfterDate=null;this.backgroundColor=null;this.backgroundGradient=null;}
    addText(t){return mkText(this,t);}addStack(){return mkStack(this);}addImage(i){return mkImg(this,i);}addSpacer(){}setPadding(){}
    presentSmall(){return Promise.resolve();}presentMedium(){return Promise.resolve();}presentLarge(){return Promise.resolve();}presentAccessoryRectangular(){return Promise.resolve();}presentAccessoryInline(){return Promise.resolve();}presentAccessoryCircular(){return Promise.resolve();}}
  class Request{constructor(u){this.url=u;this.timeoutInterval=60;out.requests.push(u);}
    async loadJSON(){if(throwNet)throw new Error('The Internet connection appears to be offline.');return JSON.parse(JSON.stringify(answer));}
    async loadImage(){if(throwNet||logoFails)throw new Error('no image');return {kind:'img',url:this.url};}}
  function Font(name,n){return{name,n};}
  Object.assign(Font,{lightSystemFont:n=>({n}),systemFont:n=>({n}),boldSystemFont:n=>({n,b:1}),mediumSystemFont:n=>({n}),semiboldSystemFont:n=>({n}),heavySystemFont:n=>({n,b:1}),boldRoundedSystemFont:n=>({n,b:1}),semiboldRoundedSystemFont:n=>({n}),regularMonospacedSystemFont:n=>({n})});
  function Color(h,a){return{h,a};}Color.dynamic=(a,b)=>({a,b});Color.white=()=>Color('#fff');Color.black=()=>Color('#000');Color.clear=()=>Color('#0000');
  class LinearGradient{constructor(){this.colors=[];this.locations=[];this.startPoint=null;this.endPoint=null;}}
  function Point(x,y){return{x,y};}function Size(w,h){return{w,h};}function Rect(x,y,w,h){return{x,y,w,h};}
  class Path{constructor(){this.ops=[];}addRoundedRect(r,a,b){this.ops.push(['rr',r]);}addRect(r){this.ops.push(['r',r]);}addEllipse(r){this.ops.push(['e',r]);}move(p){this.ops.push(['m',p]);}addLine(p){this.ops.push(['l',p]);}}
  class DrawContext{constructor(){this.size=null;this.opaque=true;this.respectScreenScale=false;this.ops=[];out.drawn.push(this);}
    setFillColor(c){this.ops.push(['fill',c]);}setStrokeColor(c){this.ops.push(['stroke',c]);}setLineWidth(w){this.ops.push(['lw',w]);}strokePath(){this.ops.push(['strokePath']);}fillEllipse(r){this.ops.push(['ellipse',r]);}fillRect(r){this.ops.push(['rect',r]);}addPath(p){this.ops.push(['path',p]);}fillPath(){this.ops.push(['fillPath']);}
    setFont(f){this.ops.push(['font',f]);}setTextColor(c){this.ops.push(['tc',c]);}setTextAlignedCenter(){}setTextAlignedLeft(){}setTextAlignedRight(){}drawTextInRect(t,r){this.ops.push(['text',String(t),r]);}getImage(){return {kind:'drawn',ctx:this};}}
  const SFSymbol={named:n=>{out.symbols.push(n);return{name:n,image:{kind:'sf',name:n},applyFont(){},applyMediumWeight(){},applyBoldWeight(){}};}};
  const fm={documentsDirectory:()=>'/docs',joinPath:(a,b)=>a+'/'+b,fileExists:p=>p in out.files,readString:p=>out.files[p],writeString:(p,s)=>{out.files[p]=s;},
    writeImage:(p,i)=>{out.files[p]=i;},readImage:p=>out.files[p]};
  const RealDate=Date;const fixed=now;
  const D=fixed?class extends RealDate{constructor(...a){super(...(a.length?a:[fixed]));}static now(){return fixed;}}:RealDate;
  const ctx={Device:{screenSize:()=>screen||{width:402,height:874},isUsingDarkAppearance:()=>false},ListWidget,Request,Font,Color,LinearGradient,Point,Size,Rect,Path,DrawContext,SFSymbol,FileManager:{local:()=>fm,iCloud:()=>fm},
    config:{runsInWidget:inWidget,widgetFamily:inWidget?family:null},
    Script:{setWidget:w=>{out.set=w;},complete:()=>{out.done=true;}},Date:D,JSON,Math,console:{log(){},warn(){},error(){}},Safari:{open:u=>{out.opened=u;}},App:{close(){}},args:{widgetParameter:null}};
  vm.createContext(ctx);
  return vm.runInContext('(async()=>{\n'+code+'\n})()',ctx).then(()=>out);
}
const allText=o=>o.texts.map(t=>t.text).concat(...o.drawn.map(dc=>dc.ops.filter(x=>x[0]==='text').map(x=>x[1]))).join(' | '); // widget text and text drawn in pictures (the ring)
// every text under a node (stack or widget)
function textsUnder(n){return n.texts.map(t=>t.text).concat(...n.children.map(textsUnder));}
module.exports={runScript,allText,textsUnder};
