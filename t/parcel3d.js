// Vismaad Creations tracking page: the suit is folded, boxed, taped, labelled and stamped in 3D (v1.0.0, 22-Dec-2026).
// Loaded by t/app.js only when the phone can show 3D; until then, and if it fails, the page shows box.jpg.
// ParcelBox.start({canvas, name, city, no, done, onFail}) -> {play, test}
(function(){
'use strict';
const clamp=(v,a=0,b=1)=>Math.min(b,Math.max(a,v)),mix=(a,b,t)=>a+(b-a)*t;
const ease=t=>{t=clamp(t);return t*t*(3-2*t)},seg=(p,a,b)=>ease((p-a)/(b-a));
function start(opt){
const T=window.THREE,canvas=opt.canvas,calm=matchMedia('(prefers-reduced-motion:reduce)').matches;
const gl=new T.WebGLRenderer({canvas,antialias:true,alpha:true});
gl.toneMapping=T.ACESFilmicToneMapping;gl.toneMappingExposure=1.05;gl.shadowMap.enabled=true;gl.shadowMap.type=T.PCFSoftShadowMap;
let W=1,H=1,dpr=Math.min(2,window.devicePixelRatio||1);
const V=(x=0,y=0,z=0)=>new T.Vector3(x,y,z),std=(color,roughness=.8,extra={})=>new T.MeshStandardMaterial({color,roughness,...extra});
function mesh(geo,mat,x=0,y=0,z=0,parent){const m=new T.Mesh(geo,mat);m.position.set(x,y,z);m.castShadow=m.receiveShadow=true;if(parent)parent.add(m);return m}
const box=(w,h,d,mat,x,y,z,p)=>mesh(new T.BoxGeometry(w,h,d),mat,x,y,z,p);
const cyl=(r,h,mat,x,y,z,p,n=24)=>mesh(new T.CylinderGeometry(r,r,h,n),mat,x,y,z,p);
function paint(w,h,draw){const c=document.createElement('canvas');c.width=w;c.height=h;draw(c.getContext('2d'),w,h);const t=new T.CanvasTexture(c);t.colorSpace=T.SRGBColorSpace;t.anisotropy=4;return t}
// a box with soft, pillow-like edges, for folded cloth
function softBox(w,h,d,r){
  const g=new T.BoxGeometry(w,h,d,12,4,10),p=g.attributes.position,v=V(),c=V();
  for(let i=0;i<p.count;i++){v.fromBufferAttribute(p,i);
    c.set(clamp(v.x,-w/2+r,w/2-r),clamp(v.y,-h/2+r*.98,h/2-r*.98),clamp(v.z,-d/2+r,d/2-r));
    v.sub(c);if(v.lengthSq()>1e-9)v.setLength(r);v.add(c);p.setXYZ(i,v.x,v.y,v.z)}
  g.computeVertexNormals();const n=g.groups[0].count,m=g.groups[2].count,e=g.index.count;g.clearGroups();g.addGroup(0,2*n,0);g.addGroup(2*n,2*m,1);g.addGroup(2*n+2*m,e-2*n-2*m,0);return g}
const cloth=paint(256,256,(g,w,h)=>{g.fillStyle='#7d1233';g.fillRect(0,0,w,h);g.strokeStyle='#d9a94e';g.fillStyle='#d9a94e';g.lineWidth=2;
  for(let y=0;y<4;y++)for(let x=0;x<4;x++){const a=x*64+32+(y%2)*32,b=y*64+32;for(const o of[0,-256]){for(let k=0;k<8;k++){g.beginPath();g.ellipse(a+o+Math.cos(k*Math.PI/4)*11,b+Math.sin(k*Math.PI/4)*11,7,3,k*Math.PI/4,0,7);g.stroke()}g.beginPath();g.arc(a+o,b,3,0,7);g.fill()}}});
cloth.wrapS=cloth.wrapT=T.RepeatWrapping;
const studio=(()=>{const s=new T.Scene();s.background=new T.Color('#8a7560');
  const lamp=(w,h,x,y,z,c,i)=>{const m=new T.Mesh(new T.PlaneGeometry(w,h),new T.MeshBasicMaterial({color:new T.Color(c).multiplyScalar(i),side:T.DoubleSide}));m.position.set(x,y,z);m.lookAt(0,0,0);s.add(m)};
  lamp(5,3,0,6,1,'#fff4e0',7);lamp(2,6,-6,1,2,'#ffe3b8',5);lamp(1.500,6,6,1,3,'#ffffff',5);lamp(4,1.500,0,2,7,'#fff0d8',3);lamp(8,8,0,-6,0,'#5a3318',.8);
  const g=new T.PMREMGenerator(gl),t=g.fromScene(s,.03).texture;g.dispose();return t})();
function stage(bg,sun=[-2.500,5,5],reach=4){
  const s=new T.Scene();s.background=new T.Color(bg);s.environment=studio;
  const l=new T.DirectionalLight('#fff1dc',2.600);l.position.set(...sun);l.castShadow=true;l.shadow.mapSize.set(1024,1024);l.shadow.radius=5;l.shadow.bias=-.0006;l.shadow.normalBias=.02;
  Object.assign(l.shadow.camera,{left:-reach,right:reach,top:reach,bottom:-reach,near:.5,far:16});s.add(l,l.target);s.sun=l;return s}
const cam=new T.PerspectiveCamera(30,1,.1,60);
function frame(at,w,h,dir){const t=Math.tan(cam.fov*Math.PI/360),d=Math.max(h/2/t,w/2/t/(W/H));
  cam.aspect=W/H;cam.position.set(...at).add(V(...dir).normalize().multiplyScalar(d));cam.lookAt(...at);cam.updateProjectionMatrix()}
  const s=stage('#0d5560',[-3,6,4],3.500),K=.022;
  s.background=null;{const f=mesh(new T.PlaneGeometry(40,40),new T.ShadowMaterial({opacity:.32}),0,0,0,s);f.rotation.x=-Math.PI/2;f.castShadow=false} // only the shadow is drawn, the page's own colour shows
  const root=new T.Group();s.add(root);
  const cardTex=paint(256,256,g=>{g.fillStyle='#c8955d';g.fillRect(0,0,256,256);for(let i=0;i<900;i++){g.fillStyle=`rgba(${Math.random()<.5?'90,55,20':'255,225,180'},${Math.random()*.09})`;g.fillRect(Math.random()*256,Math.random()*256,Math.random()*26,1)}});
  const cb=std('#ffffff',.88,{map:cardTex}),BW=1.500,BH=.62,BD=1.060;
  box(BW,K,BD,cb,0,K/2,0,root);box(BW,BH,K,cb,0,BH/2,BD/2,root);box(BW,BH,K,cb,0,BH/2,-BD/2,root);box(K,BH,BD,cb,BW/2,BH/2,0,root);box(K,BH,BD,cb,-BW/2,BH/2,0,root);
  const flap=(w,d,x,z,ry,y)=>{const o=new T.Group();o.position.set(x,BH+y,z);o.rotation.y=ry;const f=new T.Group();o.add(f);box(w,K*.7,d,cb,0,0,-d/2,f);root.add(o);return f};
  const sides=[flap(BD-.03,.5,BW/2,0,Math.PI/2,.005),flap(BD-.03,.5,-BW/2,0,-Math.PI/2,.005)],longs=[flap(BW,BD/2-.004,0,BD/2,0,.026),flap(BW,BD/2-.004,0,-BD/2,Math.PI,.026)];
  // suit: a middle panel with two wings that fold over it, then it folds again in half
  const suit=new T.Group();root.add(suit);const cm=k=>{const m=std('#fff',.6,{map:cloth.clone()});m.map.repeat.set(k,.5);m.map.offset.set(.1,.0);m.map.needsUpdate=true;return m};
  const PW=.62,PD=.86,PT=.045,panel=(mat,x,par)=>mesh(softBox(PW,PT,PD,.02),[mat,mat],x,0,0,par);
  panel(cm(.5),0,suit);
  const wing=(sg)=>{const g=new T.Group();g.position.set(sg*PW/2,PT/2,0);panel(cm(.5),sg*PW/2,g).position.y=-PT/2;suit.add(g);return g},wl=wing(-1),wr=wing(1);
  // tape
  const tape=new T.Group();tape.position.set(-BW/2-.001,BH+.038,0);root.add(tape);
  const tm=std('#e9c98a',.25,{transparent:true,opacity:.85}),strip=box(1,.004,.15,tm,.5,0,0,tape);
  const roll=new T.Group();s.add(roll);const rl=(()=>{const a=new T.Shape(),b=new T.Path();a.absarc(0,0,.15,0,Math.PI*2);b.absarc(0,0,.085,0,Math.PI*2);a.holes.push(b);const g=new T.ExtrudeGeometry(a,{depth:.15,bevelEnabled:false,curveSegments:32});g.translate(0,0,-.075);return mesh(g,[std('#ecd3a0',.6),std('#d8aa58',.3)],0,0,0,roll)})();
  const end=box(.004,.2,.15,tm,-BW/2-.013,BH-.07,0,root),end2=box(.004,.2,.15,tm,BW/2+.013,BH-.07,0,root);
  const label=mesh(new T.BoxGeometry(.62,.006,.44),std('#fff',.7,{map:paint(620,440,(g,w,h)=>{g.fillStyle='#fffdf8';g.fillRect(0,0,w,h);g.fillStyle='#1c1712';g.font='700 40px "Playfair Display",Georgia,serif';g.fillText('Vismaad Creations',30,62);g.fillRect(30,84,560,4);g.font='500 28px Inter,Arial,sans-serif';g.fillText('To: '+(opt.name||'You'),30,134,560);g.fillText(opt.city||'',30,174,560);
    let x=30;for(let i=0;i<74;i++){const b=2+((i*7919)%5);g.fillRect(x,215,b,130);x+=b+2+((i*31)%4);if(x>585)break}g.font='600 30px Inter,Arial,sans-serif';g.fillText(opt.no||'',30,398,560)})}),.34,0,.2,root);
  const stamp=new T.Group();root.add(stamp);const ink=mesh(new T.PlaneGeometry(.62,.2),new T.MeshStandardMaterial({transparent:true,roughness:.8,map:paint(620,200,(g,w,h)=>{g.strokeStyle=g.fillStyle='#b3122b';g.lineWidth=12;g.strokeRect(12,12,w-24,h-24);g.font='800 84px Inter,Arial,sans-serif';g.textAlign='center';g.textBaseline='middle';g.fillText('DISPATCHED',w/2,h/2+6,w-70)})}),-.36,BH+.042,.27,root);ink.rotation.set(-Math.PI/2,0,.16);ink.castShadow=false;
  const wood=std('#7a4a28',.45);box(.66,.09,.24,wood,0,.045,0,stamp);cyl(.05,.2,wood,0,.18,0,stamp);mesh(new T.SphereGeometry(.09,20,14),wood,0,.32,0,stamp);stamp.rotation.y=.16;
  let p=0,play=0,turn=-.5,vt=0,last=null;
  const steps=[[.0,'Fold the suit'],[.3,'Into the box'],[.47,'Close the flaps'],[.66,'Tape it'],[.8,'Label'],[.88,'Stamp']];
  function pose(){
    wl.rotation.z=-Math.PI*seg(p,.02,.16)*.985;wr.rotation.z=Math.PI*seg(p,.13,.28)*.985;wr.position.y=PT/2+PT*seg(p,.13,.28);
    suit.position.set(0,mix(1.250,.07,Math.pow(clamp((p-.3)/.15),2)),0);suit.rotation.x=.5*(1-seg(p,.22,.32));
    suit.visible=p<.68; // box is shut, so nothing shows through the seams
    const shut=(f,a,b)=>f.rotation.x=mix(3.950,0,seg(p,a,b));shut(sides[0],.46,.55);shut(sides[1],.48,.57);shut(longs[0],.55,.64);shut(longs[1],.57,.66);
    const tp=seg(p,.67,.79);tape.visible=tp>.001;strip.scale.x=Math.max(.001,tp*(BW+.024));strip.position.x=strip.scale.x/2-.01;
    end.visible=tp>.02;end2.visible=tp>.98;roll.visible=p>.6&&p<.86;const off=(1-seg(p,.6,.67))*1.200+seg(p,.79,.86)*1.600;
    root.updateMatrix();roll.position.set(-BW/2+tp*BW,BH+.19+off,0).applyMatrix4(root.matrix);roll.rotation.set(0,root.rotation.y,0);rl.rotation.z=-tp*12;
    const lb=seg(p,.79,.87);label.visible=p>.79;label.position.y=BH+.045+(1-lb)*1;label.rotation.z=(1-lb)*.7;
    const sd=p<.94?Math.pow(clamp((p-.87)/.07),3):1-seg(p,.945,1);stamp.visible=p>.87&&p<.995;stamp.position.set(-.36,BH+.045+(1-sd)*1.300,.27);ink.visible=p>=.938;
    const k=Math.exp(-Math.pow((p-.945)/.012,2))*.05;root.scale.set(1+k*.5,1-k,1+k*.5);
    }
  const fit=()=>{const z=seg(p,.4,.7);frame([0,mix(.8,.26,z),0],mix(2.9,2.15,z),mix(2.5,1.95,z),[0,.62,1])};
  // draws only while something moves, so an open page does not drain the phone
  let before=0,on=false,alive=true,shown=false;
  function draw(){root.rotation.y=turn;pose();fit();gl.render(s,cam);if(!shown){shown=true;canvas.classList.add('on')}}
  function tick(now){on=false;if(!alive||document.hidden)return;const dt=Math.min(.05,(now-before)/1000||0);before=now;
    if(play){p=clamp(p+dt/6);if(p>=1)play=0}if(!last){turn+=vt*dt;vt*=Math.exp(-dt*3)}
    draw();if(play||last||Math.abs(vt)>.01)go()}
  function go(){if(!on&&alive){on=true;requestAnimationFrame(tick)}}
  function size(){W=canvas.clientWidth||1;H=canvas.clientHeight||1;gl.setPixelRatio(dpr);gl.setSize(W,H,false);draw()}
  canvas.addEventListener('pointerdown',e=>{last={x:e.clientX};vt=0;try{canvas.setPointerCapture(e.pointerId)}catch(x){}go()});
  canvas.addEventListener('pointermove',e=>{if(!last)return;const d=e.clientX-last.x;last.x=e.clientX;turn+=d*.01;vt=d*.4});
  for(const t of['pointerup','pointercancel'])canvas.addEventListener(t,()=>{last=null;go()});
  canvas.addEventListener('webglcontextlost',e=>{e.preventDefault();alive=false;opt.onFail&&opt.onFail()});
  document.addEventListener('visibilitychange',()=>{if(!document.hidden){before=performance.now();go()}});
  addEventListener('resize',size);
  p=calm||opt.done?1:0;size();
  if(p<1){play=1;before=performance.now();go()}
  return{play(){if(calm)return;p=0;play=1;before=performance.now();go()},test:{set(v){play=0;p=v;draw()},get p(){return p}}}}
window.ParcelBox={start};
})();
