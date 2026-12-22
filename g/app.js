// Vismaad Creations scratch card (v1.0.1). Everything from the sheet goes in as text, never as HTML.
(function(){
'use strict';
const API='https://script.google.com/macros/s/AKfycbwpfwN3NXnsxyOnYUyiMvEYCLJJaqzFqzuIWMSJ2XLucP6LEHZ4nLhGuuew2HtDmEIgbQ/exec';
const $=id=>document.getElementById(id),str=v=>typeof v==='string'?v:'';
const M=['January','February','March','April','May','June','July','August','September','October','November','December'];
const inr=n=>'₹'+n.toLocaleString('en-IN');
const key=location.search.slice(1).split('&')[0],SEEN='vg_'+key;
const seen=()=>{try{return localStorage.getItem(SEEN)==='1'}catch(e){return false}};
let open=false;
function say(h,t,retry){$('title').textContent=h;$('sub').textContent=t||'';$('again').hidden=!retry}
function done(quick){
  if(open)return;open=true;try{localStorage.setItem(SEEN,'1')}catch(e){}
  const f=$('foil');if(quick)f.style.transition='none';f.classList.add('gone');
  $('reveal').hidden=true;$('copy').hidden=false;$('rules').hidden=false;
  $('sub').textContent='You have '+$('amt').textContent+' off your next order. Your code is '+$('code').textContent+'.'}

function foil(){
  const c=$('foil'),r=c.getBoundingClientRect(),d=Math.min(2,window.devicePixelRatio||1),g=c.getContext('2d');
  c.width=Math.round(r.width*d);c.height=Math.round(r.height*d);g.scale(d,d);const W=r.width,H=r.height;
  const a=g.createLinearGradient(0,0,W,H);[[0,'#b98a35'],[.35,'#f3d68c'],[.55,'#cf9f45'],[.8,'#f0cf80'],[1,'#a87726']].forEach(x=>a.addColorStop(...x));g.fillStyle=a;g.fillRect(0,0,W,H);
  g.strokeStyle='rgba(109,16,48,.16)';g.lineWidth=1.5;
  for(let y=0;y<=H+44;y+=44)for(let x=(y/44%2)*22;x<=W+44;x+=44)for(let k=0;k<8;k++){g.beginPath();g.ellipse(x+Math.cos(k*Math.PI/4)*9,y+Math.sin(k*Math.PI/4)*9,6,2.6,k*Math.PI/4,0,7);g.stroke()}
  g.fillStyle='#5a0d28';g.textAlign='center';g.textBaseline='middle';g.font='700 26px "Playfair Display",Georgia,serif';g.fillText('Scratch here',W/2,H/2);
  $('prize').classList.add('in');
  g.globalCompositeOperation='destination-out';g.strokeStyle='#000';g.lineCap=g.lineJoin='round';g.lineWidth=46;
  let last=null,n=0;const at=e=>{const b=c.getBoundingClientRect();return[e.clientX-b.left,e.clientY-b.top]};
  const rub=p=>{g.beginPath();g.moveTo(...(last||p));g.lineTo(p[0]+.01,p[1]);g.stroke();last=p;if(++n%8===0)check()};
  function check(){const q=g.getImageData(0,0,c.width,c.height).data;let z=0,t=0;for(let i=3;i<q.length;i+=4*97){t++;if(q[i]<40)z++}if(z/t>.45)done()}
  c.addEventListener('pointerdown',e=>{try{c.setPointerCapture(e.pointerId)}catch(x){}last=null;rub(at(e))});
  c.addEventListener('pointermove',e=>{if(last)rub(at(e))});
  for(const t of['pointerup','pointercancel'])c.addEventListener(t,()=>{if(last)check();last=null})}

function render(d){
  const amt=Number(d.amount),code=str(d.code);
  if(!(amt>0&&amt<=500)||!/^VC-S?\d{2,3}-[A-Z2-9]{4}$/.test(code)){say('We could not open this gift','Please reply to us on WhatsApp.');return}
  const nm=str(d.name),e=/^(\d{4})-(\d{2})-(\d{2})$/.exec(str(d.exp)),min=Number(d.min)||1500;
  say(nm?nm+', a gift for you':'A gift for you','Thank you for shopping with us. Scratch the card with your finger.');
  $('amt').textContent=inr(amt);$('code').textContent=code;
  $('rules').textContent=(e?'Valid till '+(+e[3])+' '+M[+e[2]-1]+' '+e[1]:'Valid for '+([60,90].includes(d.days)?d.days:30)+' days')+' on orders of '+inr(min)+' or more. Just share this code on WhatsApp when you order.';
  $('card').hidden=false;$('reveal').hidden=false;$('reveal').onclick=()=>done();
  $('copy').onclick=()=>{const b=$('copy'),ok=()=>{b.textContent='Copied';setTimeout(()=>{b.textContent='Copy code'},2000)},bad=()=>{b.textContent='Press and hold the code'};try{navigator.clipboard.writeText(code).then(ok,bad)}catch(x){bad()}};
  if(seen()){$('prize').classList.add('in');done(true);return}
  const go=()=>{try{foil()}catch(x){$('prize').classList.add('in');done(true)}};
  (document.fonts&&document.fonts.load?Promise.race([document.fonts.load('700 26px "Playfair Display"'),new Promise(r=>setTimeout(r,1200))]):Promise.resolve()).then(go,go)}

function load(){
  $('again').hidden=true;
  if(!/^[A-Za-z0-9_-]{1,40}\.[a-f0-9]{16}$/.test(key)){say('We could not find this gift','Please open the full link from your WhatsApp message.');return}
  say('Opening your gift…');
  const cb='_vg'+Date.now()+Math.floor(Math.random()*1e6),s=document.createElement('script');let over=false;
  const end=()=>{over=true;clearTimeout(tm);s.remove();setTimeout(()=>{delete window[cb]},60000)};
  const fail=()=>{if(over)return;end();say('We could not load this just now','Please check your internet and try again.',true)};
  const tm=setTimeout(fail,25000);
  window[cb]=d=>{if(over)return;end();const st=d&&d.state;
    if(d&&d.ok===true)render(d);
    else if(st==='used')say('This gift has been used','Thank you for ordering with us again.');
    else if(st==='expired')say('This gift has ended','Its last date has passed.');
    else if(st==='closed')say('This gift is not available','Please message us on WhatsApp if you have a question.');
    else if(st==='notfound')say('We could not find this gift','If the message is new, please try again in a few minutes.',true);
    else say('We could not load this just now','Please try again in a minute.',true)};
  s.onerror=fail;s.src=API+'?action=gift&k='+encodeURIComponent(key)+'&callback='+cb;document.head.append(s)}
$('again').onclick=load;load();
})();
