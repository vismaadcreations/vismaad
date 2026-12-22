// Vismaad Creations catalogue: 3D suit rail (v2.0.0, 22-Dec-2026). Loaded by catalogue.html only when the phone can show 3D.
// Every colour in stock hangs on a rail as a small cloth simulation. The cloth is cut from the shop's own photo
// (the "fabric area" marked in the app). A colour with no area hangs as a framed photo.
// window.SuitRail.start({canvas, items, space, onChange, onView, onFail}) -> {go, open, close, step, stop, resize, ...}
(function(){
'use strict';
const clamp=(v,a=0,b=1)=>Math.min(b,Math.max(a,v)),mix=(a,b,t)=>a+(b-a)*t;
const KINDS={ // how each fabric falls and shines
  silk:{bend:.08,wind:.9,rough:.38,sheen:.5,op:1,g:1},soft:{bend:.02,wind:1.3,rough:.75,sheen:.3,op:1,g:.8},
  organza:{bend:.3,wind:1.7,rough:.45,sheen:.6,op:.86,g:.6},velvet:{bend:.16,wind:.25,rough:.95,sheen:1,op:1,g:1.5},cotton:{bend:.12,wind:.6,rough:.85,sheen:.15,op:1,g:1}};
function kindOf(text){text=String(text||'').toLowerCase();
  if(/velvet/.test(text))return'velvet';if(/organza|tissue|net\b/.test(text))return'organza';
  if(/georgette|chiffon|chinon|chinnon|crepe|crêpe/.test(text))return'soft';if(/cotton|lawn|khadi|linen|muslin|mulmul|wool|toosh|pashmina/.test(text))return'cotton';return'silk'}
// How a cut piece of photo is laid out on the cloth: mirrored tiles, keeping the print's own proportions
function tiling(w,h,W,H){const r=h/w,cols=clamp(Math.round(W*r/H),2,6),tw=W/cols,th=tw*r,once=th>H*.72&&th<H*1.45;return{cols,tw,th:once?H:th,rows:once?1:Math.ceil(H/th)}}
const goodArea=a=>!!a&&['x','y','w','h'].every(k=>typeof a[k]==='number'&&isFinite(a[k]))&&a.x>=0&&a.y>=0&&a.w>=.02&&a.h>=.02&&a.x+a.w<=1.001&&a.y+a.h<=1.001;

function start(opt){
const T=window.THREE,canvas=opt.canvas,items=opt.items,calm=matchMedia('(prefers-reduced-motion:reduce)').matches;
const gl=new T.WebGLRenderer({canvas,antialias:true,powerPreference:'high-performance'});
gl.toneMapping=T.ACESFilmicToneMapping;gl.toneMappingExposure=1.05;gl.shadowMap.enabled=true;gl.shadowMap.type=T.PCFSoftShadowMap;
let W=1,H=1,dpr=Math.min(2,window.devicePixelRatio||1),dead=false;
const V=(x=0,y=0,z=0)=>new T.Vector3(x,y,z),std=(color,roughness,extra)=>new T.MeshStandardMaterial(Object.assign({color,roughness},extra));
const mesh=(geo,mat,x,y,z,parent)=>{const m=new T.Mesh(geo,mat);m.position.set(x,y,z);m.castShadow=m.receiveShadow=true;parent.add(m);return m};
const cyl=(r,h,mat,x,y,z,p,n)=>mesh(new T.CylinderGeometry(r,r,h,n),mat,x,y,z,p);
const scene=new T.Scene();scene.background=new T.Color('#ead9c4');
{ // soft light panels, so the brass has something to reflect
  const s=new T.Scene();s.background=new T.Color('#8a7560');
  const lamp=(w,h,x,y,z,c,i)=>{const m=new T.Mesh(new T.PlaneGeometry(w,h),new T.MeshBasicMaterial({color:new T.Color(c).multiplyScalar(i),side:T.DoubleSide}));m.position.set(x,y,z);m.lookAt(0,0,0);s.add(m)};
  lamp(5,3,0,6,1,'#fff4e0',7);lamp(2,6,-6,1,2,'#ffe3b8',5);lamp(1.5,6,6,1,3,'#ffffff',5);lamp(4,1.5,0,2,7,'#fff0d8',3);lamp(8,8,0,-6,0,'#5a3318',.8);
  const g=new T.PMREMGenerator(gl);scene.environment=g.fromScene(s,.03).texture;g.dispose()}
{const l=new T.DirectionalLight('#fff1dc',2.6);l.position.set(-2.6,5.2,5);l.castShadow=true;l.shadow.mapSize.set(1024,1024);l.shadow.radius=5;l.shadow.bias=-.0006;l.shadow.normalBias=.02;
  Object.assign(l.shadow.camera,{left:-4.5,right:4.5,top:4.5,bottom:-4.5,near:.5,far:16});scene.add(l,l.target)}
{ // plaster wall with a scalloped arch
  const plaster=std('#e9d5bb',.95),wall=new T.Shape([[-8,-1],[8,-1],[8,8],[-8,8]].map(p=>new T.Vector2(p[0],p[1]))),hole=new T.Path(),hw=1.45,spring=2.15,n=7;
  hole.moveTo(-hw,.02);hole.lineTo(-hw,spring);const pt=i=>{const a=Math.PI*(1-i/n);return[Math.cos(a)*hw,spring+Math.sin(a)*1.25]};
  for(let i=0;i<n;i++){const a=pt(i),b=pt(i+1),mx=(a[0]+b[0])/2,my=(a[1]+b[1])/2,o=1.3;hole.quadraticCurveTo(mx*o,spring+(my-spring)*o,b[0],b[1])}
  hole.lineTo(hw,.02);hole.closePath();wall.holes.push(hole);
  mesh(new T.ExtrudeGeometry(wall,{depth:.4,bevelEnabled:true,bevelSize:.03,bevelThickness:.03,bevelSegments:2,curveSegments:10}),plaster,0,0,-1.35,scene);
  mesh(new T.PlaneGeometry(12,9),std('#f0d9bd',1),0,3,-2.1,scene);mesh(new T.PlaneGeometry(20,12),std('#d9bd9b',.85),0,0,1,scene).rotation.x=-Math.PI/2}
const brass=std('#d9a441',.22,{metalness:1});cyl(.026,12,brass,0,2.72,0,scene,24).rotation.z=Math.PI/2;
const cam=new T.PerspectiveCamera(30,1,.1,60),ray=new T.Raycaster(),ndc=new T.Vector2();
const hit=(e,objs)=>{ndc.set(e.x/W*2-1,1-e.y/H*2);ray.setFromCamera(ndc,cam);return ray.intersectObjects(objs,false)[0]};

// ---- cloth ----
const NX=25,NY=24,LX=1.5,LY=2.25,dx=LX/(NX-1),dy=LY/(NY-1),N=NX*NY,links=[];
for(let j=0;j<NY;j++)for(let i=0;i<NX;i++){const a=j*NX+i; // kind: 0 across, 1 down, 2 diagonal, 3 bend
  if(j<NY-1)links.push([a,a+NX,dy,1]);if(i<NX-1)links.push([a,a+1,dx,0]);
  if(i<NX-1&&j<NY-1)links.push([a,a+NX+1,Math.hypot(dx,dy),2],[a+1,a+NX,Math.hypot(dx,dy),2]);
  if(j<NY-2)links.push([a,a+2*NX,2*dy,3]);if(i<NX-2)links.push([a,a+2,2*dx,3])}
const LA=new Uint16Array(links.map(l=>l[0])),LB=new Uint16Array(links.map(l=>l[1])),LR=new Float32Array(links.map(l=>l[2])),LK=new Uint8Array(links.map(l=>l[3]));
const pieces=new Map(),NEAR=4.5; // only suits near the middle exist in 3D, so a long catalogue stays light
let pos=0,to=0,open=-1,grab=null,first=null,time=0,near=false;

function picture(url){return new Promise((ok,no)=>{const im=new Image();im.crossOrigin='anonymous';im.onload=()=>ok(im);im.onerror=no;im.src=url})}
function clothTexture(img,a){const c=document.createElement('canvas');c.width=512;c.height=768;const g=c.getContext('2d'),sw=a.w*img.naturalWidth,sh=a.h*img.naturalHeight,sx=a.x*img.naturalWidth,sy=a.y*img.naturalHeight,t=tiling(sw,sh,512,768);
  g.imageSmoothingQuality='high';for(let r=0;r<t.rows;r++)for(let k=0;k<t.cols;k++){g.save();g.translate(k*t.tw+(k%2?t.tw:0),r*t.th+(r%2?t.th:0));g.scale(k%2?-1:1,r%2?-1:1);g.drawImage(img,sx,sy,sw,sh,0,0,t.tw+.6,t.th+.6);g.restore()}
  return finish(new T.CanvasTexture(c))}
function finish(t){t.colorSpace=T.SRGBColorSpace;t.anisotropy=8;t.needsUpdate=true;return t}
function make(i){
  const item=items[i],isCloth=goodArea(item.area)&&!!item.areaPhoto,it={i,isCloth,x:0,y:2.48,z:0,a:0,c:isCloth?.47:1,fresh:true,gone:false};
  const h=it.h=new T.Group();it.rod=cyl(.018,1,brass,0,0,0,h,12);it.rod.rotation.z=Math.PI/2;cyl(.008,.13,brass,0,.065,0,h,8);mesh(new T.TorusGeometry(.045,.008,8,20,Math.PI*1.4),brass,0,.17,0,h).rotation.z=-.5;scene.add(h);
  if(isCloth){const f=it.f=KINDS[item.kind]||KINDS.silk,g=it.g=new T.PlaneGeometry(LX,LY,NX-1,NY-1);g.attributes.position.setUsage(T.DynamicDrawUsage);g.boundingSphere=new T.Sphere(V(0,1.5,0),50);
    it.m=mesh(g,new T.MeshPhysicalMaterial({color:'#e8dccb',side:T.DoubleSide,roughness:f.rough,sheen:f.sheen,sheenRoughness:.4,sheenColor:new T.Color('#fff0dc'),opacity:f.op,transparent:f.op<1,depthWrite:true}),0,0,0,scene);it.m.frustumCulled=false;
    it.p=g.attributes.position.array;it.q=new Float32Array(it.p)}
  else{it.g=new T.BoxGeometry(1.06,1.4,.02);it.m=mesh(it.g,[0,1,2,3,4,5].map(k=>std(k===4?'#f3e8d8':'#fffaf2',.8)),0,0,0,scene)}
  const wear=t=>{if(it.gone||dead){t.dispose();return}const m=isCloth?it.m.material:it.m.material[4];if(m.map)m.map.dispose();m.map=t;m.color.set('#ffffff');m.needsUpdate=true;it.dressed=true};
  if(isCloth)picture(item.areaPhoto).then(im=>wear(clothTexture(im,item.area))).catch(()=>{});
  else if(item.photo)picture(item.photo).then(im=>{const t=finish(new T.Texture(im)),r=(im.naturalWidth/im.naturalHeight)/(1.06/1.4);if(r>1){t.repeat.set(1/r,1);t.offset.set((1-1/r)/2,0)}else{t.repeat.set(1,r);t.offset.set(0,1-r)}wear(t)}).catch(()=>{});
  pieces.set(i,it);return it}
function drop(it){it.gone=true;scene.remove(it.m,it.h);it.g.dispose();[].concat(it.m.material).forEach(m=>{if(m.map)m.map.dispose();m.dispose()});it.h.traverse(o=>{if(o.geometry)o.geometry.dispose()});pieces.delete(it.i)}
function pin(it){
  it.h.position.set(it.x,it.y,it.z);it.h.rotation.y=it.a;
  if(!it.isCloth){it.rod.scale.y=1.02;it.m.position.set(it.x,it.y-.72,it.z);it.m.rotation.y=it.a+(calm?0:Math.sin(time*.8+it.i)*.03);it.fresh=false;return}
  const c=it.c,A=dx*Math.sqrt(Math.max(0,1-c*c))/.866,ca=Math.cos(it.a),sa=Math.sin(it.a),p=it.p,q=it.q;it.rod.scale.y=LX*c+.06;
  for(let k=0;k<NX;k++){const u=(k/(NX-1)-.5)*LX*c,w=A*Math.sin(k*Math.PI/3),x=it.x+u*ca+w*sa,z=it.z-u*sa+w*ca;
    if(it.fresh)for(let j=0;j<NY;j++){const o=(j*NX+k)*3;p[o]=q[o]=x;p[o+1]=q[o+1]=it.y-j*dy;p[o+2]=q[o+2]=z}
    else{const o=k*3;p[o]=q[o]=x;p[o+1]=q[o+1]=it.y;p[o+2]=q[o+2]=z}}
  it.fresh=false}
function place(dt){
  pos=mix(pos,to,1-Math.exp(-dt*9));const r=1-Math.exp(-dt*5);
  for(const it of[...pieces.values()])if(Math.abs(it.i-pos)>NEAR+1)drop(it);
  for(let i=Math.max(0,Math.ceil(pos-NEAR));i<=Math.min(items.length-1,Math.floor(pos+NEAR));i++){
    const it=pieces.get(i)||make(i),d=i-pos,on=i===open,away=open>=0&&!on;
    const x=d*.66+(away?Math.sign(d||1)*.75:0),z=on?.75:0,y=on?2.56:2.48,a=on?0:clamp(d*.8,-.95,.95),c=!it.isCloth?1:on?.9:.47;
    if(it.fresh)Object.assign(it,{x,y,z,a,c});else{it.x=mix(it.x,x,open>=0?r:1-Math.exp(-dt*14));it.y=mix(it.y,y,r);it.z=mix(it.z,z,r);it.a=mix(it.a,a,r*1.3);it.c=mix(it.c,c,r)}
    pin(it)}}
function sim(it){
  const f=it.f,p=it.p,q=it.q,wind=calm?0:f.wind;
  for(let k=NX;k<N;k++){const o=k*3,vx=(p[o]-q[o])*.982,vy=(p[o+1]-q[o+1])*.982,vz=(p[o+2]-q[o+2])*.982;q[o]=p[o];q[o+1]=p[o+1];q[o+2]=p[o+2];
    const w=Math.sin(time*1.3+p[o]*2.1+it.i)*Math.sin(time*.7+p[o+1]*1.7)*.00042*wind*k/N;p[o]+=vx+w*.35;p[o+1]+=vy-.0027*f.g;p[o+2]+=vz+w}
  if(grab&&grab.it===it)for(const[k,w]of grab.near){const o=k*3,s=.45*w;p[o]+=(grab.at.x-p[o])*s;p[o+1]+=(grab.at.y-p[o+1])*s;p[o+2]+=(grab.at.z-p[o+2])*s}
  for(let n=0;n<5;n++)for(let l=0;l<LA.length;l++){const a=LA[l]*3,b=LB[l]*3,ax=p[b]-p[a],ay=p[b+1]-p[a+1],az=p[b+2]-p[a+2],d=Math.sqrt(ax*ax+ay*ay+az*az)||1e-6,r=LR[l],kind=LK[l];
    let st=kind<2?1:kind===2?.35:f.bend;if(d<r)st*=kind===3?1:.12; // cloth folds easily, but does not stretch
    const wa=a<NX*3?0:1,wb=b<NX*3?0:1,sum=wa+wb;if(!sum)continue;const k=(d-r)/d*st/sum;p[a]+=ax*k*wa;p[a+1]+=ay*k*wa;p[a+2]+=az*k*wa;p[b]-=ax*k*wb;p[b+1]-=ay*k*wb;p[b+2]-=az*k*wb}
  for(let k=NX;k<N;k++){const o=k*3;if(p[o+2]<-.8)p[o+2]=-.8;if(p[o+1]<.02)p[o+1]=.02}}
const step=dt=>{time+=dt;place(dt);for(const it of pieces.values())if(it.isCloth)sim(it)};
function draw(){for(const it of pieces.values())if(it.isCloth){it.g.attributes.position.needsUpdate=true;it.g.computeVertexNormals()}gl.render(scene,cam)}

// ---- view ----
function resize(){const s=opt.space();W=Math.max(1,s.width);H=Math.max(1,s.height);gl.setPixelRatio(dpr);gl.setSize(W,H,false);
  const use=Math.max(.35,(H-s.top-s.bottom)/H),t=Math.tan(cam.fov*Math.PI/360),w=open>=0?1.75:1.95,d=Math.max(2.85/2/t/use,w/2/t/(W/H));
  cam.aspect=W/H;cam.position.set(0,1.45+d*.03,d);cam.lookAt(0,1.45,0);cam.setViewOffset(W,H,0,(s.bottom-s.top)/2,W,H);cam.updateProjectionMatrix()}
const index=()=>open>=0?open:clamp(Math.round(to),0,items.length-1);
const tell=()=>{opt.onChange(index(),open>=0);resize()};
function go(i){i=clamp(i,0,items.length-1);if(open>=0){openAt(i);return}to=i;tell()}
function openAt(i){i=clamp(i,0,items.length-1);open=i;to=i;opt.onView(i);tell()}
function close(){if(open<0)return;open=-1;tell()}
function down(e){const list=[...pieces.values()],h=hit(e,list.map(p=>p.m)),it=h&&list.find(p=>p.m===h.object);first={x:e.x,to,moved:0,i:it?it.i:-1};
  if(it&&it.i===open&&it.isCloth){const P=h.point,near=[];for(let k=NX;k<N;k++){const o=k*3,d=Math.hypot(it.p[o]-P.x,it.p[o+1]-P.y,it.p[o+2]-P.z);if(d<.2)near.push([k,1-d/.2])}
    grab={it,near,at:P.clone(),plane:new T.Plane(V(0,0,1),-P.z-.25)}}}
function move(e){if(!first)return;first.moved=Math.max(first.moved,Math.abs(e.x-first.x));
  if(grab){hit(e,[]);const v=V();if(ray.ray.intersectPlane(grab.plane,v))grab.at.copy(v)}
  else if(open<0){const was=index();to=clamp(first.to-(e.x-first.x)/W*3.2,-.3,items.length-.7);if(index()!==was)opt.onChange(index(),false)}}
function up(){if(!first)return;const f=first,tap=f.moved<8,g=grab;first=grab=null;if(g)return;
  if(tap){if(f.i>=0&&f.i!==open)openAt(f.i);else if(f.i<0)close()}else if(open<0){to=index();tell()}else if(f.moved>50)go(open+(f.dir||0))}
const off=[],on=(t,n,f,o)=>{t.addEventListener(n,f,o);off.push(()=>t.removeEventListener(n,f,o))};
let finger=null;const at=e=>{const b=canvas.getBoundingClientRect();return{x:e.clientX-b.left,y:e.clientY-b.top}};
on(canvas,'pointerdown',e=>{if(finger!==null)return;finger=e.pointerId;try{canvas.setPointerCapture(finger)}catch(x){}down(at(e))});
on(canvas,'pointermove',e=>{if(e.pointerId===finger){if(first)first.dir=e.clientX-canvas.getBoundingClientRect().left<first.x?1:-1;move(at(e))}});
for(const n of['pointerup','pointercancel'])on(canvas,n,e=>{if(e.pointerId===finger){finger=null;up()}});
on(window,'resize',()=>{if(!dead)resize()});
on(canvas,'webglcontextlost',e=>{e.preventDefault();if(!dead){stop();opt.onFail('lost')}});
const STEP=1/60;let before=0,bank=0,slow=0,frames=0,manual=!!opt.manual,paused=false;
function tick(now){if(dead||manual)return;requestAnimationFrame(tick);const dt=Math.min(.1,(now-before)/1000);before=now;if(document.hidden||paused)return;
  try{bank=Math.min(bank+dt,STEP*3);while(bank>=STEP){step(STEP);bank-=STEP}draw()}catch(e){console.error(e);stop();opt.onFail('error');return}
  // a phone that cannot keep up draws fewer pixels instead of dropping frames
  if(++frames>40){slow=dt>.024?slow+1:Math.max(0,slow-1);if(slow>30&&dpr>1){dpr=Math.max(1,dpr-.35);slow=0;frames=0;resize()}}}
function stop(){if(dead)return;dead=true;off.forEach(f=>f());for(const it of[...pieces.values()])drop(it);gl.dispose()}
tell();step(STEP);draw();if(!manual)requestAnimationFrame(t=>{before=t;tick(t)});
return{go,openAt,close,stop,resize,index,isOpen:()=>open>=0,pause:v=>{paused=!!v},
  test:{pieces,run(n){for(let i=0;i<n;i++)step(STEP)},draw,info:gl.info,hold(){manual=true}}}}
window.SuitRail={start,kindOf,tiling,goodArea};
})();
