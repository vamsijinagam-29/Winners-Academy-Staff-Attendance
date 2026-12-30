const $=s=>document.querySelector(s),KEY='wa-att';
const esc=s=>String(s).replace(/[&<>"']/g,c=>'&#'+c.charCodeAt(0)+';');
const ist=(o,d=new Date())=>new Intl.DateTimeFormat('en-CA',{timeZone:'Asia/Kolkata',...o}).format(d);
const today=()=>ist({year:'numeric',month:'2-digit',day:'2-digit'});
const time=t=>t?ist({hour:'2-digit',minute:'2-digit',hour12:true},new Date(t)):'';
const dur=r=>r&&r.out?Math.floor((r.out-r.in)/36e5)+'h '+Math.floor((r.out-r.in)/6e4%60)+'m':'';
let db={locked:false,lat:null,lon:null,holidays:[],att:{},leaves:[],log:[],users:[
 {u:'superadmin',p:'super123',name:'Super Admin',role:'super'},{u:'admin',p:'admin123',name:'Admin',role:'admin'},
 {u:'ravi',p:'ravi123',name:'Ravi Kumar (sample)',role:'staff',joined:today()},{u:'lakshmi',p:'lakshmi123',name:'Lakshmi Devi (sample)',role:'staff',joined:today()}]};
try{db=JSON.parse(localStorage.getItem(KEY))||db}catch(e){}
let me=null,watch=null,day=today(),month=today().slice(0,7),who='';
const save=()=>localStorage.setItem(KEY,JSON.stringify(db));
const say=t=>{$('#msg').textContent=t;clearTimeout(say.t);say.t=setTimeout(()=>$('#msg').textContent='',6000)};
const log=t=>{db.log.unshift(`${today()} ${time(Date.now())}: ${me.name} ${t}`);db.log.length=Math.min(db.log.length,200)};
const staff=()=>db.users.filter(x=>x.role==='staff');

function status(s,d){
 const r=db.att[s.u+'|'+d],l=db.leaves.find(x=>x.u===s.u&&x.date===d);
 if(r)return r.out?'Present':d<today()?'Missed exit':'In academy';
 if(l)return{Approved:'Leave with permission',Rejected:'Leave without permission',Pending:'Leave pending'}[l.state];
 if(d<s.joined||d>today())return'';
 if(new Date(d+'T00:00Z').getUTCDay()===0||db.holidays.includes(d))return'Holiday';
 return d===today()?'Not marked':'Leave without permission';
}
const HEAD=['Date','Staff','Entry (IST)','Exit (IST)','Duration','Status'];
const row=(s,d)=>{const r=db.att[s.u+'|'+d];return[d,s.name,time(r?.in),time(r?.out),dur(r),status(s,d)]};
const daily=()=>staff().map(s=>row(s,day));
const monthly=s=>{const[y,m]=month.split('-').map(Number);return Array.from({length:new Date(y,m,0).getDate()},(_,i)=>row(s,month+'-'+String(i+1).padStart(2,'0')))};
const table=(h,rows)=>`<div class="scroll"><table><tr>${h.map(x=>`<th>${x}</th>`).join('')}</tr>${rows.map(r=>`<tr>${r.map(c=>`<td>${esc(c)}</td>`).join('')}</tr>`).join('')}</table></div>`;

function excel(rows,name){
 if(!window.XLSX)return say('Excel needs an internet connection. Reconnect and reload.');
 const b=XLSX.utils.book_new(),ws=XLSX.utils.aoa_to_sheet([HEAD,...rows]);ws['!cols']=[12,24,12,12,10,26].map(wch=>({wch}));
 XLSX.utils.book_append_sheet(b,ws,'Attendance');XLSX.writeFile(b,name+'.xlsx');
}
function image(rows,name){
 const c=document.createElement('canvas'),w=[120,240,110,110,100,230],W=910;c.width=W;c.height=(rows.length+2)*32;
 const g=c.getContext('2d');g.fillStyle='#fff';g.fillRect(0,0,W,c.height);g.fillStyle='#0b1d44';g.font='bold 18px sans-serif';g.fillText('Winners Academy Rajam: Staff Attendance',8,22);
 [HEAD,...rows].forEach((r,i)=>{let x=0,y=(i+1)*32;g.font=(i?'':'bold ')+'14px sans-serif';r.forEach((v,j)=>{g.strokeStyle='#bbb';g.strokeRect(x,y,w[j],32);g.fillText(v,x+8,y+21,w[j]-16);x+=w[j]})});
 const a=document.createElement('a');a.download=name+'.png';a.href=c.toDataURL();a.click();
}

const metres=(a,b,c,d)=>{const r=Math.PI/180,h=Math.sin((c-a)*r/2)**2+Math.cos(a*r)*Math.cos(c*r)*Math.sin((d-b)*r/2)**2;return 12742000*Math.asin(Math.sqrt(h))};
const locate=ok=>navigator.geolocation?navigator.geolocation.getCurrentPosition(p=>ok(p.coords),()=>say('Allow location access and try again.'),{enableHighAccuracy:true,timeout:15000,maximumAge:0}):say('This browser cannot read location.');
function mark(kind){
 if(db.lat===null)return say('Admin has not set the academy location yet.');
 locate(c=>{
  if(db.locked||!me)return;
  if(c.accuracy>100)return say('Location is not accurate enough. Move near a window and try again.');
  if(metres(c.latitude,c.longitude,db.lat,db.lon)>100)return say('Go to Academy and mark your attendance.');
  const k=me.u+'|'+today();
  if(kind==='in'){if(db.att[k])return;db.att[k]={in:Date.now()}}else{if(!db.att[k]||db.att[k].out)return;db.att[k].out=Date.now()}
  log('marked '+(kind==='in'?'entry':'exit'));save();render();
 });
}
function autoExit(){
 watch=navigator.geolocation?.watchPosition(({coords:c})=>{
  const r=db.att[me.u+'|'+today()];
  if(db.lat!==null&&r&&!r.out&&c.accuracy<=100&&metres(c.latitude,c.longitude,db.lat,db.lon)-c.accuracy>100){r.out=Date.now();log('was marked out automatically');save();render()}
 },()=>{},{enableHighAccuracy:true});
}

const reports=()=>`<div class="card wide"><h3>Daily report</h3><input type="date" data-f="day" value="${day}">${table(HEAD,daily())}<p><button data-a="dx">Download Excel</button> <button data-a="di" class="ghost">Download image</button></p></div>
<div class="card wide"><h3>Monthly report</h3><select data-f="who">${staff().map(s=>`<option value="${esc(s.u)}" ${s.u===who?'selected':''}>${esc(s.name)}</option>`).join('')}</select><input type="month" data-f="month" value="${month}">${staff().length?table(HEAD,monthly(picked()))+'<p><button data-a="mx">Download Excel</button> <button data-a="mi" class="ghost">Download image</button></p>':'<p>Add a staff member to see reports.</p>'}</div>`;
const picked=()=>staff().find(s=>s.u===who)||staff()[0];

function render(){
 $('#home').hidden=!!me;$('#app').hidden=!me;$('#navBtn').textContent=me?'Sign out':'Sign in';
 if(!me){document.querySelectorAll('.reveal').forEach(e=>e.classList.add('in'));return}
 let h=`<section><h2>${esc(me.name)}</h2>`;
 if(me.role==='staff'){
  const r=db.att[me.u+'|'+today()];
  h+=`<div class="cards"><div class="card"><h3>Today</h3><p>Entry: ${time(r?.in)||'not marked'}<br>Exit: ${time(r?.out)||'not marked'}<br>Duration: ${dur(r)||'not yet'}</p>${!r?'<button data-a="in">Mark entry</button>':!r.out?'<button data-a="out">Mark exit</button>':''}</div>
  <form class="card" id="leave"><h3>Apply for leave</h3><label>Date<input type="date" name="date" min="${today()}" required></label><label>Reason<input name="why" required></label><button>Send request</button></form></div>
  <div class="card wide"><h3>My leave requests</h3>${table(['Date','Reason','State'],db.leaves.filter(l=>l.u===me.u).map(l=>[l.date,l.why,l.state]))}</div>
  <div class="card wide"><h3>This month</h3>${table(HEAD,monthly(me))}</div>`;
 }else{
  h+='<div class="cards">';
  if(me.role==='super')h+=`<div class="card"><h3>Site access</h3><p>${db.locked?'Admin and staff logins are locked.':'All logins are open.'}</p><button data-a="lock">${db.locked?'Unlock logins':'Lock all logins'}</button></div>`;
  h+=`<form class="card" id="add"><h3>Add staff</h3><label>Name<input name="name" required></label><label>Username<input name="u" required></label><label>Password<input name="p" minlength="6" required></label><button>Add staff</button></form>
  <form class="card" id="place"><h3>Academy location</h3><label>Latitude<input name="lat" type="number" step="any" min="-90" max="90" value="${db.lat??''}" required></label><label>Longitude<input name="lon" type="number" step="any" min="-180" max="180" value="${db.lon??''}" required></label><button>Save location</button> <button type="button" class="ghost" data-a="here">Use where I am</button></form>
  <form class="card" id="hol"><h3>Holiday</h3><label>Date (Sundays are already off)<input type="date" name="date" required></label><button>Add holiday</button></form></div>
  <div class="card wide"><h3>Staff</h3>${staff().map(s=>`<p>${esc(s.name)} <button class="ghost" data-a="del" data-id="${esc(s.u)}">Remove</button></p>`).join('')}</div>
  <div class="card wide"><h3>Leave requests</h3>${db.leaves.map((l,i)=>`<p>${esc(l.date)}, ${esc(l.u)}: ${esc(l.why)} (${l.state}) <button data-a="ok" data-id="${i}">Approve</button> <button class="ghost" data-a="no" data-id="${i}">Cancel request</button></p>`).join('')||'<p>No requests yet.</p>'}</div>
  <div class="card wide"><h3>Fix a missed exit</h3>${Object.entries(db.att).filter(([k,r])=>!r.out&&k.split('|')[1]<today()).map(([k])=>`<form class="fix" data-id="${esc(k)}"><label>${esc(k.replace('|',', '))}: exit time<input type="time" name="t" required></label><button>Save exit</button></form>`).join('')||'<p>Nothing to fix.</p>'}</div>
  ${reports()}<div class="card wide"><h3>Activity</h3>${table(['Event'],db.log.map(x=>[x]))}</div>`;
 }
 $('#app').innerHTML=h+'</section>';
}
function logout(){if(watch!=null)navigator.geolocation.clearWatch(watch);watch=null;me=null;render()}

$('#loginForm').onsubmit=e=>{e.preventDefault();
 const x=db.users.find(x=>x.u===$('#u').value.trim()&&x.p===$('#p').value);
 if(!x)return say('Username or password is wrong.');
 if(db.locked&&x.role!=='super')return say('Logins are locked. Contact the site provider.');
 me=x;e.target.reset();if(x.role==='staff')autoExit();render();scrollTo(0,0)};
$('#navBtn').onclick=()=>me?logout():$('#login').scrollIntoView();
document.addEventListener('change',e=>{const f=e.target.dataset.f;if(!f||!e.target.value)return;if(f==='day')day=e.target.value;if(f==='month')month=e.target.value;if(f==='who')who=e.target.value;render()});
document.addEventListener('submit',e=>{const f=e.target;if(f.id==='loginForm')return;e.preventDefault();const v=Object.fromEntries(new FormData(f));
 if(f.id==='leave'){if(db.leaves.some(l=>l.u===me.u&&l.date===v.date))return say('You already applied for that date.');db.leaves.push({u:me.u,...v,state:'Pending'});log('applied for leave on '+v.date)}
 if(f.id==='add'){const u=v.u.trim();if(u.includes('|')||db.users.some(x=>x.u===u)||Object.keys(db.att).some(k=>k.startsWith(u+'|')))return say('Choose a different username.');db.users.push({...v,u,role:'staff',joined:today()});log('added '+v.name)}
 if(f.id==='place'){db.lat=+v.lat;db.lon=+v.lon;log('saved the academy location')}
 if(f.id==='hol'){db.holidays.push(v.date);log('added holiday '+v.date)}
 if(f.className==='fix'){const k=f.dataset.id,t=Date.parse(k.split('|')[1]+'T'+v.t+':00+05:30');if(t<=db.att[k].in)return say('Exit must be after entry.');db.att[k].out=t;log('corrected exit for '+k)}
 save();render()});
document.addEventListener('click',e=>{const a=e.target.dataset.a,id=e.target.dataset.id;if(!a)return;
 if(a==='in'||a==='out')return mark(a);
 if(a==='dx')return excel(daily(),'attendance-'+day);
 if(a==='di')return image(daily(),'attendance-'+day);
 if(a==='mx'||a==='mi')return(a==='mx'?excel:image)(monthly(picked()),picked().u+'-'+month);
 if(a==='here')return locate(c=>{$('#place [name=lat]').value=c.latitude;$('#place [name=lon]').value=c.longitude;say(`Accurate to about ${Math.round(c.accuracy)} m. Press Save location.`)});
 if(a==='lock'){db.locked=!db.locked;log(db.locked?'locked logins':'unlocked logins')}
 if(a==='del'){if(e.target.textContent!=='Confirm remove'){e.target.textContent='Confirm remove';return}db.users=db.users.filter(x=>x.u!==id);db.leaves=db.leaves.filter(l=>l.u!==id);log('removed '+id)}
 if(a==='ok'||a==='no'){const l=db.leaves[id];l.state=a==='ok'?'Approved':'Rejected';log(`${l.state.toLowerCase()} leave for ${l.u} on ${l.date}`)}
 save();render()});
setInterval(()=>$('#clock').textContent=ist({day:'2-digit',month:'short',hour:'2-digit',minute:'2-digit',second:'2-digit'})+' IST',1000);
new IntersectionObserver(es=>es.forEach(x=>x.isIntersecting&&x.target.classList.add('in'))).observe($('#help'));
new IntersectionObserver(es=>es.forEach(x=>x.isIntersecting&&x.target.classList.add('in'))).observe($('#login'));
render();
