/* AI Business Analyst Studio - by Rohit Chausali. No libraries, works offline. */
let sd=42;const rnd=()=>(sd=(sd*1664525+1013904223)%4294967296)/4294967296;
const avg=a=>a.length?a.reduce((s,v)=>s+v,0)/a.length:0;
const fmt=v=>Math.abs(v)>=1e5||(v!==0&&Math.abs(v)<.01)?v.toExponential(1):+v.toFixed(2);
const f3=v=>isFinite(v)?+v.toFixed(3):'-';
function shuffle(a){for(let i=a.length-1;i>0;i--){const j=rnd()*(i+1)|0;[a[i],a[j]]=[a[j],a[i]]}return a}

/* ---------- file parsing ---------- */
function parseCSV(t){t=t.replace(/^\uFEFF/,'');const first=t.split(/\r?\n/)[0]||'';
const d=[',',';','\t','|'].map(c=>[c,first.split(c).length]).sort((a,b)=>b[1]-a[1])[0][0];
const rows=[];let r=[],f='',q=false;
for(let i=0;i<t.length;i++){const c=t[i];
if(q){if(c=='"'){if(t[i+1]=='"'){f+='"';i++}else q=false}else f+=c}
else if(c=='"')q=true;else if(c==d){r.push(f);f=''}
else if(c=='\n'||c=='\r'){if(c=='\r'&&t[i+1]=='\n')i++;r.push(f);rows.push(r);r=[];f=''}else f+=c}
if(f!==''||r.length){r.push(f);rows.push(r)}return rows.filter(r=>r.some(x=>x!==''))}

async function unzip(buf){const u=new Uint8Array(buf),v=new DataView(buf),fs={};let e=u.length-22;
while(e>=0&&v.getUint32(e,true)!==0x06054b50)e--;if(e<0)throw Error('Not a valid .xlsx file');
const n=v.getUint16(e+10,true);let p=v.getUint32(e+16,true);
for(let i=0;i<n;i++){const m=v.getUint16(p+10,true),cs=v.getUint32(p+20,true),nl=v.getUint16(p+28,true),xl=v.getUint16(p+30,true),cl=v.getUint16(p+32,true),off=v.getUint32(p+42,true);
const name=new TextDecoder().decode(u.subarray(p+46,p+46+nl)),st=off+30+v.getUint16(off+26,true)+v.getUint16(off+28,true);
fs[name]={m,d:u.subarray(st,st+cs)};p+=46+nl+xl+cl}return fs}
async function getF(fs,n){const f=fs[n];if(!f)return null;let d=f.d;
if(f.m){d=new Uint8Array(await new Response(new Blob([d]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).arrayBuffer())}
return new TextDecoder().decode(d)}
const XML=s=>new DOMParser().parseFromString(s,'text/xml');
async function readXlsx(buf){const fs=await unzip(buf),ss=[],sx=await getF(fs,'xl/sharedStrings.xml');
if(sx)XML(sx).querySelectorAll('si').forEach(si=>ss.push([...si.querySelectorAll('t')].map(t=>t.textContent).join('')));
const wb=XML(await getF(fs,'xl/workbook.xml')),rel=XML(await getF(fs,'xl/_rels/workbook.xml.rels')),tg={};
rel.querySelectorAll('Relationship').forEach(r=>tg[r.getAttribute('Id')]=r.getAttribute('Target'));
const sheets=[...wb.querySelectorAll('sheet')].map(s=>{const t=tg[s.getAttribute('r:id')];return{name:s.getAttribute('name'),path:t[0]=='/'?t.slice(1):'xl/'+t}});
return{fs,ss,sheets}}
async function sheetRows(W,i){const xml=await getF(W.fs,W.sheets[i].path),rows=[];
XML(xml).querySelectorAll('row').forEach(rw=>{const a=[];rw.querySelectorAll('c').forEach(c=>{const t=c.getAttribute('t'),v=c.querySelector('v');let val=v?v.textContent:'';
if(t=='s')val=W.ss[+val];else if(t=='inlineStr')val=c.textContent;
let k=0;for(const ch of c.getAttribute('r').replace(/\d/g,''))k=k*26+ch.charCodeAt(0)-64;a[k-1]=val});
rows.push(Array.from(a,x=>x===undefined?'':x))});return rows.filter(r=>r.some(x=>x!==''))}

/* ---------- metrics ---------- */
function regM(y,p,k){const m=avg(y),ss=y.reduce((s,v,i)=>s+(v-p[i])**2,0),st=y.reduce((s,v)=>s+(v-m)**2,0),n=y.length,r2=1-ss/(st||1);
return{R2:r2,AdjR2:1-(1-r2)*(n-1)/Math.max(1,n-k-1),RMSE:Math.sqrt(ss/n),MAE:avg(y.map((v,i)=>Math.abs(v-p[i]))),MAPE:avg(y.map((v,i)=>v?Math.abs((v-p[i])/v):null).filter(v=>v!==null))*100}}
function clsM(y,p,K){const cm=Array.from({length:K},()=>Array(K).fill(0));y.forEach((v,i)=>cm[v][p[i]]++);let P=0,Rc=0,F=0;
for(let k=0;k<K;k++){const tp=cm[k][k],fp=cm.reduce((s,r)=>s+r[k],0)-tp,fn=cm[k].reduce((a,b)=>a+b)-tp,pr=tp/(tp+fp||1),rc=tp/(tp+fn||1);P+=pr;Rc+=rc;F+=2*pr*rc/(pr+rc||1)}
return{Accuracy:y.filter((v,i)=>v==p[i]).length/y.length,Precision:P/K,Recall:Rc/K,F1:F/K,cm}}
function tsM(y,p){const e=y.map((v,i)=>v-p[i]);return{MAE:avg(e.map(Math.abs)),RMSE:Math.sqrt(avg(e.map(v=>v*v))),MAPE:avg(y.map((v,i)=>v?Math.abs(e[i]/v):null).filter(v=>v!==null))*100,sMAPE:avg(y.map((v,i)=>{const d=Math.abs(v)+Math.abs(p[i]);return d?200*Math.abs(e[i])/d:0}))}}

/* ---------- regression / classification models (X rows are standardised) ---------- */
function solve(A,b){const n=b.length;for(let i=0;i<n;i++){let m=i;for(let r=i+1;r<n;r++)if(Math.abs(A[r][i])>Math.abs(A[m][i]))m=r;
[A[i],A[m]]=[A[m],A[i]];[b[i],b[m]]=[b[m],b[i]];const d=A[i][i]||1e-9;
for(let r=i+1;r<n;r++){const k=A[r][i]/d;for(let c=i;c<n;c++)A[r][c]-=k*A[i][c];b[r]-=k*b[i]}}
const x=Array(n).fill(0);for(let i=n-1;i>=0;i--){let s=b[i];for(let c=i+1;c<n;c++)s-=A[i][c]*x[c];x[i]=s/(A[i][i]||1e-9)}return x}
function ridge(X,y,l){const p=X[0].length+1,A=Array.from({length:p},()=>Array(p).fill(0)),b=Array(p).fill(0);
X.forEach((r,k)=>{const z=[1,...r];for(let i=0;i<p;i++){b[i]+=z[i]*y[k];for(let j=0;j<p;j++)A[i][j]+=z[i]*z[j]}});
for(let i=1;i<p;i++)A[i][i]+=l;const w=solve(A,b);
return{pred:r=>w[0]+r.reduce((s,v,i)=>s+v*w[i+1],0),imp:w.slice(1).map(Math.abs)}}
function lasso(X,y){const n=X.length,p=X[0].length,ym=avg(y),w=Array(p).fill(0),res=y.map(v=>v-ym),lam=.1;
for(let it=0;it<60;it++)for(let j=0;j<p;j++){let rho=0,z=0;for(let i=0;i<n;i++){rho+=X[i][j]*(res[i]+w[j]*X[i][j]);z+=X[i][j]**2}rho/=n;z/=n;
const nw=Math.abs(rho)<=lam?0:(rho-Math.sign(rho)*lam)/(z||1);for(let i=0;i<n;i++)res[i]+=(w[j]-nw)*X[i][j];w[j]=nw}
return{pred:r=>ym+r.reduce((s,v,i)=>s+v*w[i],0),imp:w.map(Math.abs)}}
function knn(X,y,o){const k=5;return{pred:r=>{const d=X.map((x,i)=>[x.reduce((s,v,j)=>s+(v-r[j])**2,0),i]).sort((a,b)=>a[0]-b[0]).slice(0,k);
if(!o.cls)return avg(d.map(e=>y[e[1]]));const c={};d.forEach(e=>c[y[e[1]]]=(c[y[e[1]]]||0)+1);return +Object.keys(c).sort((a,b)=>c[b]-c[a])[0]}}}
function tree(X,y,o){const md=o.d||6,cls=o.cls,mf=o.mf,K=o.K,p=X[0].length,im=Array(p).fill(0);
const cnt=ix=>{const c=Array(K).fill(0);ix.forEach(i=>c[y[i]]++);return c};
const leaf=ix=>cls?(c=>c.indexOf(Math.max(...c)))(cnt(ix)):avg(ix.map(i=>y[i]));
const imp=ix=>{if(cls)return 1-cnt(ix).reduce((s,v)=>s+(v/ix.length)**2,0);const m=avg(ix.map(i=>y[i]));return avg(ix.map(i=>(y[i]-m)**2))};
function build(ix,d){if(d>=md||ix.length<5||imp(ix)<1e-12)return{v:leaf(ix)};let best=null,fs=[...Array(p).keys()];
if(mf)fs=shuffle(fs).slice(0,mf);
for(const j of fs){const vs=[...new Set(ix.map(i=>X[i][j]))].sort((a,b)=>a-b),st=Math.max(1,Math.floor(vs.length/12));
for(let s=st;s<vs.length;s+=st){const t=(vs[s-1]+vs[s])/2,L=[],Rr=[];ix.forEach(i=>(X[i][j]<=t?L:Rr).push(i));if(!L.length||!Rr.length)continue;
const sc=(L.length*imp(L)+Rr.length*imp(Rr))/ix.length;if(!best||sc<best.sc)best={sc,j,t,L,Rr}}}
if(!best)return{v:leaf(ix)};im[best.j]+=ix.length*(imp(ix)-best.sc);return{j:best.j,t:best.t,l:build(best.L,d+1),r:build(best.Rr,d+1)}}
const root=build(X.map((_,i)=>i),0);
return{pred:r=>{let n=root;while(n.v===undefined)n=r[n.j]<=n.t?n.l:n.r;return n.v},imp:im}}
function forest(X,y,o){const Ts=[],n=X.length,p=X[0].length,mf=o.cls?Math.max(1,Math.sqrt(p)|0):Math.max(1,p/3|0);
for(let t=0;t<25;t++){const ix=Array.from({length:n},()=>rnd()*n|0);Ts.push(tree(ix.map(i=>X[i]),ix.map(i=>y[i]),{...o,mf}))}
return{pred:r=>{const v=Ts.map(t=>t.pred(r));if(!o.cls)return avg(v);const c={};v.forEach(a=>c[a]=(c[a]||0)+1);return +Object.keys(c).sort((a,b)=>c[b]-c[a])[0]},
imp:Ts[0].imp.map((_,j)=>avg(Ts.map(t=>t.imp[j])))}}
function gboost(X,y){const m=avg(y),Ts=[];let res=y.map(v=>v-m);
for(let t=0;t<40;t++){const tr=tree(X,res,{d:3});Ts.push(tr);res=res.map((v,i)=>v-.15*tr.pred(X[i]))}
return{pred:r=>m+.15*Ts.reduce((s,t)=>s+t.pred(r),0),imp:Ts[0].imp.map((_,j)=>Ts.reduce((s,t)=>s+t.imp[j],0))}}
const sm=z=>{const m=Math.max(...z),e=z.map(v=>Math.exp(v-m)),s=e.reduce((a,b)=>a+b);return e.map(v=>v/s)};
function logit(X,y,o){const K=o.K,p=X[0].length,n=X.length,W=Array.from({length:K},()=>Array(p+1).fill(0)),sc=(w,x)=>w[0]+x.reduce((a,v,j)=>a+v*w[j+1],0);
for(let it=0;it<150;it++){const G=W.map(w=>w.map(()=>0));
X.forEach((x,i)=>{const s=sm(W.map(w=>sc(w,x)));for(let k=0;k<K;k++){const e=s[k]-(y[i]==k?1:0);G[k][0]+=e;x.forEach((v,j)=>G[k][j+1]+=e*v)}});
W.forEach((w,k)=>w.forEach((_,j)=>w[j]-=.5*G[k][j]/n+(j?.001*w[j]:0)))}
return{pred:r=>{const s=W.map(w=>sc(w,r));return s.indexOf(Math.max(...s))},imp:Array.from({length:p},(_,j)=>avg(W.map(w=>Math.abs(w[j+1]))))}}
function nbayes(X,y,o){const p=X[0].length,st=[];
for(let k=0;k<o.K;k++){const R=X.filter((_,i)=>y[i]==k),mu=Array.from({length:p},(_,j)=>avg(R.map(r=>r[j])));
st.push({pr:Math.log((R.length+1)/(X.length+o.K)),mu,v:mu.map((m,j)=>avg(R.map(r=>(r[j]-m)**2))+1e-3)})}
return{pred:r=>{let b=0,bs=-1e18;st.forEach((s,k)=>{const l=s.pr+r.reduce((a,v,j)=>a-.5*Math.log(s.v[j])-(v-s.mu[j])**2/(2*s.v[j]),0);if(l>bs){bs=l;b=k}});return b}}}
const REG={'Linear Regression':X=>X,'Ridge':0,'Lasso':0,'KNN':0,'Decision Tree':0,'Random Forest':0,'Gradient Boosting':0};
REG['Linear Regression']=(X,y)=>ridge(X,y,1e-6);REG['Ridge']=(X,y)=>ridge(X,y,10);REG['Lasso']=lasso;
REG['KNN']=(X,y)=>knn(X,y,{});REG['Decision Tree']=(X,y)=>tree(X,y,{});REG['Random Forest']=(X,y)=>forest(X,y,{});REG['Gradient Boosting']=gboost;
const CLS={'Logistic Regression':logit,'Naive Bayes':nbayes,'KNN':(X,y)=>knn(X,y,{cls:1}),'Decision Tree':(X,y,o)=>tree(X,y,{...o,cls:1}),'Random Forest':(X,y,o)=>forest(X,y,{...o,cls:1})};

/* ---------- time series models ---------- */
function ses(a,h){let b=[1e99,0];for(let al=.1;al<1;al+=.1){let l=a[0],s=0;for(let i=1;i<a.length;i++){s+=(a[i]-l)**2;l=al*a[i]+(1-al)*l}if(s<b[0])b=[s,l]}return Array(h).fill(b[1])}
function holt(a,h){let b=[1e99];for(let al=.1;al<1;al+=.2)for(let be=.1;be<1;be+=.2){let l=a[0],t=a[1]-a[0],s=0;
for(let i=1;i<a.length;i++){const f=l+t;s+=(a[i]-f)**2;const nl=al*a[i]+(1-al)*f;t=be*(nl-l)+(1-be)*t;l=nl}if(s<b[0])b=[s,l,t]}
return Array.from({length:h},(_,i)=>b[1]+b[2]*(i+1))}
function hwint(a,h,m){if(m<2||a.length<2*m)throw Error('needs at least 2 full seasons');let best=[1e99];
for(let al=.1;al<1;al+=.2)for(let be=.1;be<1;be+=.4)for(let ga=.1;ga<1;ga+=.4){let l=avg(a.slice(0,m)),t=(avg(a.slice(m,2*m))-l)/m;const s=a.slice(0,m).map(v=>v-l);let e=0;
for(let i=m;i<a.length;i++){const f=l+t+s[i%m];e+=(a[i]-f)**2;const nl=al*(a[i]-s[i%m])+(1-al)*(l+t);t=be*(nl-l)+(1-be)*t;s[i%m]=ga*(a[i]-nl)+(1-ga)*s[i%m];l=nl}
if(e<best[0])best=[e,l,t,[...s]]}
const[,l,t,s]=best;return Array.from({length:h},(_,i)=>l+t*(i+1)+s[(a.length+i)%m])}
function ar(a,h){const p=3,X=[],y=[];for(let i=p;i<a.length;i++){X.push(a.slice(i-p,i));y.push(a[i])}
const r=ridge(X,y,1e-3),b=[...a];for(let i=0;i<h;i++)b.push(r.pred(b.slice(-p)));return b.slice(a.length)}
const TS={'Naive':(a,h)=>Array(h).fill(a[a.length-1]),
'Seasonal Naive':(a,h,m)=>Array.from({length:h},(_,i)=>a[a.length-m+i%m]),
'Moving Average':(a,h,m)=>Array(h).fill(avg(a.slice(-Math.min(a.length,Math.max(3,m>1?m:3))))),
'Linear Trend':(a,h)=>{const r=ridge(a.map((_,i)=>[i]),a,0);return Array.from({length:h},(_,i)=>r.pred([a.length+i]))},
'Exp Smoothing':ses,'Holt (trend)':holt,'Holt-Winters':hwint,'AR(3)':ar};

/* ---------- charts (canvas, no libraries) ---------- */
function cc(){const s=getComputedStyle(document.documentElement),g=k=>s.getPropertyValue(k).trim();return{tx:g('--tx'),mu:g('--mu'),bd:g('--bd'),p:g('--p')}}
function setup(cv){const d=devicePixelRatio||1,w=cv.clientWidth,h=cv.clientHeight;cv.width=w*d;cv.height=h*d;const g=cv.getContext('2d');g.scale(d,d);return[g,w,h]}
function plot(cv,S,o={}){const[g,w,h]=setup(cv),c=cc(),m={l:55,r:15,t:26,b:30};
const xs=S.flatMap(s=>s.x),ys=S.flatMap(s=>[...s.y,...(s.lo||[]),...(s.hi||[])]).filter(isFinite);
let x0=Math.min(...xs),x1=Math.max(...xs),y0=Math.min(...ys),y1=Math.max(...ys);if(x0==x1)x1++;if(y0==y1)y1++;
const X=v=>m.l+(v-x0)/(x1-x0)*(w-m.l-m.r),Y=v=>h-m.b-(v-y0)/(y1-y0)*(h-m.t-m.b);
g.font='11px sans-serif';g.lineWidth=1;
for(let i=0;i<=4;i++){const v=y0+(y1-y0)*i/4,y=Y(v),xv=x0+(x1-x0)*i/4;g.strokeStyle=c.bd;g.beginPath();g.moveTo(m.l,y);g.lineTo(w-m.r,y);g.stroke();
g.fillStyle=c.mu;g.fillText(fmt(v),4,y+4);g.fillText(o.xl?o.xl(xv):fmt(xv),Math.min(X(xv)-14,w-60),h-10)}
g.fillStyle=c.tx;g.font='bold 12px sans-serif';g.fillText(o.title||'',m.l,14);g.font='11px sans-serif';
S.forEach(s=>{g.strokeStyle=g.fillStyle=s.c;
if(s.lo){g.globalAlpha=.2;g.beginPath();s.x.forEach((v,i)=>g[i?'lineTo':'moveTo'](X(v),Y(s.hi[i])));for(let i=s.x.length-1;i>=0;i--)g.lineTo(X(s.x[i]),Y(s.lo[i]));g.fill();g.globalAlpha=1}
if(s.dot){g.globalAlpha=.6;s.x.forEach((v,i)=>{g.beginPath();g.arc(X(v),Y(s.y[i]),2.5,0,7);g.fill()});g.globalAlpha=1}
else{g.setLineDash(s.dash?[5,4]:[]);g.lineWidth=2;g.beginPath();s.x.forEach((v,i)=>g[i?'lineTo':'moveTo'](X(v),Y(s.y[i])));g.stroke();g.setLineDash([])}});
let lx=w-m.r;g.textAlign='right';S.filter(s=>s.n).reverse().forEach(s=>{const t='\u25CF '+s.n;g.fillStyle=s.c;g.fillText(t,lx,14);lx-=g.measureText(t).width+12})}
function bars(cv,L,V,title){const[g,w,h]=setup(cv),c=cc(),mx=Math.max(...V,1e-9),bh=Math.min(24,(h-30)/L.length);
g.font='bold 12px sans-serif';g.fillStyle=c.tx;g.fillText(title,0,14);g.font='11px sans-serif';
L.forEach((l,i)=>{const y=26+i*bh,bw=(w-170)*V[i]/mx;g.fillStyle=c.mu;g.textAlign='right';g.fillText(l.slice(0,22),130,y+bh*.65);g.fillStyle=c.p;g.fillRect(138,y+2,Math.max(1,bw),bh-5);g.textAlign='left';g.fillStyle=c.tx;g.fillText(fmt(V[i]),142+bw,y+bh*.65)})}

/* ---------- app (browser only) ---------- */
if(typeof document!=='undefined'){
const $=s=>document.querySelector(s),tick=()=>new Promise(r=>setTimeout(r,30)),esc=s=>String(s).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
let C={},N={},T={},H=[],n=0,WB=null,RES=null,li,FN='',STAT=null,NC0=0,N0={},LAST=null,CFG={};
const BLUE='#3B82F6',TEAL='#14B8A6';

/* loader: types J A I   S H R E E   R A M letter by letter */
function loader(on,msg){const L=$('#loader'),full='J A I   S H R E E   R A M';L.classList.toggle('show',on);$('#ls').textContent=msg||'';clearInterval(li);
if(!on)return;if(matchMedia('(prefers-reduced-motion:reduce)').matches){$('#lt').textContent=full;return}
let i=0;$('#lt').textContent='';li=setInterval(()=>{i=(i+1)%(full.length+10);$('#lt').textContent=full.slice(0,i||1)},130)}
const status=m=>{$('#ls').textContent=m};
const TITLES={dash:['Dashboard','Overview of the current dataset'],s1:['Upload Data','CSV or Excel, processed on this device'],s2:['Data Profile','Column types, missing values and data health'],s3:['Correlations','How numeric columns move together'],s4:['Run Analysis','Pick a task, target and features'],s5:['Results','Model comparison, metrics and charts']};
function go(id){document.querySelectorAll('.view').forEach(v=>v.classList.toggle('on',v.id==id));document.querySelectorAll('#nav button').forEach(b=>b.classList.toggle('act',b.dataset.go==id));$('#vt').textContent=TITLES[id][0];$('#vs').textContent=TITLES[id][1];scrollTo(0,0);if(id=='s5'&&RES&&RES.redraw)RES.redraw()}
document.querySelectorAll('#nav button').forEach(b=>b.onclick=()=>go(b.dataset.go));
$('#toprun').onclick=()=>H.length?$('#run').click():go('s1');
function dash(){const s=STAT,has=H.length&&s,cnt=k=>H.slice(0,NC0).filter(h=>T[h]==k).length,ok=(c,t)=>`<div class="chk ${c}">[${{pass:'PASS',info:'INFO',warn:'WARNING'}[c]}] ${t}</div>`;
const st=!has?['NO DATA','y']:s.score>=80?['GOOD','g']:s.score>=60?['FAIR','y']:['POOR','r'];
$('#kpis').innerHTML=[['ROWS',has?n:0,''],['COLUMNS',NC0,''],['NUMERIC COLUMNS',cnt('num'),''],['MISSING CELLS',has?s.mc:0,''],['DUPLICATE ROWS',has?s.dup:0,''],['HEALTH SCORE',has?s.score:0,'/100']].map(k=>`<div class="kpi"><span>${k[0]}</span><b>${k[1]}<small>${k[2]}</small></b></div>`).join('')+`<div class="kpi"><span>OVERALL STATUS</span><b>${st[0]}</b><span class="badge ${st[1]}" style="display:inline-block;margin-top:4px;color:#fff">${st[0]}</span></div>`+(LAST?[['BEST MODEL',LAST.model],['TEST '+LAST.sl,LAST.sv],[LAST.tl,LAST.tv],['ACCEPTANCE',LAST.status]].map(k=>`<div class="kpi"><span>${k[0]}</span><b style="font-size:1.1rem">${esc(k[1])}</b></div>`).join(''):'');
$('#sum').innerHTML=has?`<p>File: <b>${esc(FN)}</b></p><p><b>${n}</b> rows, <b>${NC0}</b> columns</p><p>Numbers: <b>${cnt('num')}</b> &middot; Categories: <b>${cnt('cat')}</b> &middot; Dates: <b>${cnt('date')}</b></p>`:'<p class="tip">No file loaded yet.</p>';
$('#chk').innerHTML=!has?ok('warn','No data loaded yet. Add a CSV or Excel file on the Upload Data page.'):
(s.mc==0?ok('pass','No missing values.'):ok(s.mc/(n*H.length)>.05?'warn':'info',s.mc+' missing cells will be filled automatically when models run.'))+
(s.dup==0?ok('pass','No duplicate rows.'):ok('warn',s.dup+' duplicate rows found.'))+
(n<30?ok('warn','Fewer than 30 rows. Model results will be unreliable.'):ok('pass',n+' rows is enough for modelling.'))+
(cnt('num')==0?ok('warn','No numeric columns, so regression and forecasting are not possible.'):'')+
(cnt('date')?ok('info','Date column found. Time series forecasting is available.'):ok('info','No date column. Time series forecasting is not available.'))}
const show=(id,v=true)=>$(id).classList.toggle('hide',!v);

/* theme */
function theme(t){document.documentElement.dataset.theme=t;try{localStorage.setItem('theme',t)}catch(e){}RES&&RES.redraw&&RES.redraw()}
let t0;try{t0=localStorage.getItem('theme')}catch(e){}
theme(t0||(matchMedia('(prefers-color-scheme:dark)').matches?'dark':'light'));
dash();go('dash');
$('#th').onclick=()=>theme(document.documentElement.dataset.theme=='dark'?'light':'dark');

/* upload */
$('#drop').onclick=()=>$('#file').click();
$('#drop').onkeydown=e=>{if(e.key=='Enter')$('#file').click()};
$('#file').onchange=e=>e.target.files[0]&&openFile(e.target.files[0]);
$('#drop').ondragover=e=>{e.preventDefault();$('#drop').classList.add('over')};
$('#drop').ondragleave=()=>$('#drop').classList.remove('over');
$('#drop').ondrop=e=>{e.preventDefault();$('#drop').classList.remove('over');e.dataTransfer.files[0]&&openFile(e.dataTransfer.files[0])};
async function openFile(f){loader(true,'Reading file...');await tick();$('#err').textContent='';
try{if(f.size>5e7)throw Error('File is larger than 50 MB.');FN=f.name;
if(/\.xlsx$/i.test(f.name)){WB=await readXlsx(await f.arrayBuffer());$('#sheet').innerHTML=WB.sheets.map((s,i)=>`<option value="${i}">${esc(s.name)}</option>`).join('');show('#shw',WB.sheets.length>1);setData(await sheetRows(WB,0))}
else if(/\.xls$/i.test(f.name))throw Error('Old .xls files are not supported offline. In Excel choose Save As and pick .xlsx or .csv.');
else{let t=await f.text();if(t.includes('\uFFFD'))t=new TextDecoder('windows-1252').decode(await f.arrayBuffer());show('#shw',false);setData(parseCSV(t))}}
catch(e){$('#err').textContent='Could not read the file: '+e.message}loader(false)}
$('#sheet').onchange=async e=>{loader(true,'Reading sheet...');await tick();try{setData(await sheetRows(WB,+e.target.value))}catch(x){$('#err').textContent=x.message}loader(false)};
$('#sample').onclick=()=>{FN='Sample sales data';sd=7;const reg=['North','South','East','West'],R=[['Month','AdSpend','Price','Region','Sales']];
for(let i=0;i<60;i++){const ad=50+rnd()*50,pr=20+rnd()*10;R.push([`${2021+(i/12|0)}-${String(i%12+1).padStart(2,'0')}-01`,ad.toFixed(1),pr.toFixed(1),reg[i%4],(200+i*3+ad*2-pr*4+30*Math.sin(i/12*2*Math.PI)+rnd()*20).toFixed(1)])}
const sc=R.slice(1).map(r=>+r[1]-2*+r[2]+rnd()*60),md=[...sc].sort((x,y)=>x-y)[30];R[0].push('HighSales');R.slice(1).forEach((r,i)=>r.push(sc[i]>md?'Yes':'No'));show('#shw',false);$('#err').textContent='';setData(R)};

function setData(rows){if(rows.length<2)throw Error('The file has no data rows.');
const hs=rows[0].map((h,i)=>String(h??'').trim()||'col'+(i+1));H=hs.map((h,i)=>hs.indexOf(h)<i?h+'_'+(i+1):h);n=rows.length-1;C={};N={};T={};
H.forEach((h,j)=>C[h]=rows.slice(1).map(r=>String(r[j]??'').trim()));
H.forEach(h=>{let ne=C[h].filter(x=>x!=='');const num=x=>+String(x).replace(/,/g,'');
const isN=ne.length&&ne.filter(x=>isFinite(num(x))).length>=.9*ne.length;
if(isN&&/date|time|month|day|period/i.test(h)&&ne.every(x=>num(x)>20000&&num(x)<70000)){C[h]=C[h].map(x=>x===''?x:new Date(Math.round((num(x)-25569)*864e5)).toISOString().slice(0,10));T[h]='date';return}
if(isN){T[h]='num';N[h]=C[h].map(x=>x===''?NaN:num(x));return}
ne=C[h].filter(x=>x!=='');T[h]=ne.length&&/\d/.test(ne[0])&&ne.filter(x=>isFinite(Date.parse(x))).length>=.9*ne.length?'date':'cat'});
NC0=H.length;H.filter(h=>T[h]=='date').forEach(h=>{const u=x=>/^\d{4}-\d\d-\d\d/.test(x);[['year',x=>u(x)?+x.slice(0,4):new Date(x).getFullYear()],['month',x=>u(x)?+x.slice(5,7):new Date(x).getMonth()+1]].forEach(([k,f])=>{const nm=h+'_'+k;C[nm]=C[h].map(x=>isFinite(Date.parse(x))?String(f(x)):'');N[nm]=C[nm].map(x=>x===''?NaN:+x);T[nm]='num';H.push(nm)})});
N0=N;LAST=null;profile();corr();fillSel();dash();go('dash')}
const table=(hd,rows)=>`<div class="tw"><table><tr>${hd.map(h=>`<th>${esc(h)}</th>`).join('')}</tr>${rows.map(r=>`<tr>${r.map(c=>`<td>${esc(c)}</td>`).join('')}</tr>`).join('')}</table></div>`;
function profile(){let ms=0,mc=0;const rows=H.map(h=>{const v=C[h],mi=v.filter(x=>x==='').length;ms+=mi/n;mc+=mi;const u=new Set(v).size;let s='';
if(T[h]=='num'){const a=N[h].filter(isFinite).sort((x,y)=>x-y),q=p=>a[Math.floor(p*(a.length-1))],iq=q(.75)-q(.25),mu=avg(a),sv=Math.sqrt(avg(a.map(v=>(v-mu)**2))),ol=a.filter(v=>v<q(.25)-1.5*iq||v>q(.75)+1.5*iq).length;s=`mean ${fmt(mu)}, median ${fmt(q(.5))}, sd ${fmt(sv)}, min ${fmt(a[0])}, max ${fmt(a[a.length-1])}, outliers ${ol}`}return[h,T[h]=='num'?'number':T[h]=='date'?'date':'category/text',(100*mi/n).toFixed(1)+'%',u,s]});
const dup=n-new Set(Array.from({length:n},(_,i)=>H.map(h=>C[h][i]).join('\u0001'))).size,score=Math.max(0,Math.round(100-150*ms/H.length-100*dup/n));STAT={mc,dup,score};
$('#prof').innerHTML=`<p><b>${n}</b> rows, <b>${NC0}</b> columns, <b>${dup}</b> duplicate rows. Data health score: <span class="badge ${score>=80?'g':score>=60?'y':'r'}">${score}/100</span></p><p class="tip">Missing values are filled automatically when models run (median for numbers, most common for categories).</p>`+table(['Column','Type','Missing','Unique','Summary'],rows)+`<p class="tip">First rows</p>`+table(H,Array.from({length:Math.min(5,n)},(_,i)=>H.map(h=>C[h][i])))}
function corr(){const cols=H.filter(h=>T[h]=='num').slice(0,10);if(cols.length<2){$('#eda').innerHTML='<p class="tip">Need at least two numeric columns.</p>';return}
const r=(a,b)=>{const p=N[a].map((v,i)=>[v,N[b][i]]).filter(q=>isFinite(q[0])&&isFinite(q[1])),ma=avg(p.map(q=>q[0])),mb=avg(p.map(q=>q[1]));let s=0,x=0,y=0;p.forEach(q=>{s+=(q[0]-ma)*(q[1]-mb);x+=(q[0]-ma)**2;y+=(q[1]-mb)**2});return s/Math.sqrt(x*y||1)};
$('#eda').innerHTML=`<table><tr><th></th>${cols.map(c=>`<th>${esc(c)}</th>`).join('')}</tr>${cols.map(a=>`<tr><th>${esc(a)}</th>${cols.map(b=>{const v=r(a,b);return`<td style="background:rgba(249,115,22,${Math.abs(v).toFixed(2)});color:${Math.abs(v)>.55?'#fff':'inherit'}">${v.toFixed(2)}</td>`}).join('')}</tr>`).join('')}</table>`}

/* selection */
function fillSel(){const o=hs=>hs.map(h=>`<option>${esc(h)}</option>`).join('');$('#target').innerHTML=o(H);$('#date').innerHTML=o(H.filter(h=>T[h]=='date'));
const nums=H.filter(h=>T[h]=='num');if(nums.length)$('#target').value=nums[nums.length-1];sync()}
function sync(){const k=$('#task').value,t=$('#target').value;show('#dw',k=='ts');show('#pw',k=='ts');show('#hw',k=='ts');show('#fw',k!='ts');
$('#feat').innerHTML=H.filter(h=>h!==t&&T[h]!='date'&&!(T[h]=='cat'&&new Set(C[h]).size>20&&new Set(C[h]).size>n/2)).map(h=>`<option selected>${esc(h)}</option>`).join('');
const u=new Set(C[t]).size,hasD=H.some(h=>T[h]=='date');
$('#rec').textContent=T[t]=='num'&&u>10?'Suggestion: "'+t+'" is a number, so use Regression'+(hasD?' or Time series (you have a date column).':'.'):'Suggestion: "'+t+'" has '+u+' distinct values, so use Classification.'}
$('#task').onchange=sync;$('#target').onchange=sync;

/* design matrix: impute + one-hot + standardise using TRAIN rows only */
function design(F,tr){const specs=F.map(h=>{if(T[h]=='num'){const v=tr.map(i=>N[h][i]).filter(isFinite).sort((a,b)=>a-b);return{h,m:(CFG.miss=='mean'?avg(v):CFG.miss=='mode'?mode(v):v[v.length>>1])||0}}
const c={};tr.forEach(i=>{const s=C[h][i];c[s]=(c[s]||0)+1});return{h,L:Object.keys(c).sort((a,b)=>c[b]-c[a]).slice(0,8)}});
const names=specs.flatMap(s=>s.L?s.L.map(l=>s.h+'='+l):[s.h]),
row=(i,ov)=>specs.flatMap(s=>s.L?s.L.map(l=>C[s.h][i]===l?1:0):[isFinite(N[s.h][i])?N[s.h][i]*(ov&&ov.h==s.h?ov.k:1):s.m]),X=tr.map(i=>row(i)),
mu=names.map((_,j)=>avg(X.map(r=>r[j]))),sg=names.map((_,j)=>Math.sqrt(avg(X.map(r=>(r[j]-mu[j])**2)))||1);
return{names,f:(i,ov)=>row(i,ov).map((v,j)=>(v-mu[j])/sg[j])}}

const mode=a=>{const c={};let b=a[0],bc=0;a.forEach(x=>{c[x]=(c[x]||0)+1;if(c[x]>bc){bc=c[x];b=x}});return b};
const BV=()=>+$('#bv').value||1,CUR=()=>$('#cur').value||'';
const stat=c=>c.some(x=>x[0]=='fail')?'REVIEW':c.some(x=>x[0]=='warn')?'CAUTION':'PASS';
const chk=c=>'<div style="margin-top:10px">'+c.map(x=>`<div class="chk ${x[0]}">[${{pass:'PASS',warn:'WARNING',fail:'FAIL'}[x[0]]}] ${esc(x[1])}</div>`).join('')+'</div>';
function grp(names,imp){const m={};names.forEach((nm,j)=>{const k=nm.split('=')[0];m[k]=(m[k]||0)+Math.abs(imp[j])});const t=Object.values(m).reduce((a,b)=>a+b,0)||1;return Object.entries(m).map(([k,v])=>[k,100*v/t]).sort((a,b)=>b[1]-a[1])}
/* cleaning chosen by the user: runs on a copy of the numbers, original data stays untouched */
function applyClean(used){CFG={miss:$('#cm').value,out:$('#co').value,dd:$('#cd').value=='1'};N={};Object.keys(N0).forEach(h=>N[h]=N0[h].slice());
const bnd={};used.filter(h=>N[h]).forEach(h=>{const v=N[h].filter(isFinite).sort((a,b)=>a-b),q=p=>v[Math.floor(p*(v.length-1))],i=q(.75)-q(.25);bnd[h]=[q(.25)-1.5*i,q(.75)+1.5*i]});
let cap=0,dup=0,out=0,mis=0;const ok=new Array(n).fill(true);
if(CFG.out=='cap')for(const h in bnd)N[h]=N[h].map(x=>{if(!isFinite(x))return x;const c=Math.min(Math.max(x,bnd[h][0]),bnd[h][1]);if(c!=x)cap++;return c});
if(CFG.dd){const st=new Set();for(let i=0;i<n;i++){const k=H.map(h=>C[h][i]).join('\u0001');if(st.has(k)){ok[i]=false;dup++}else st.add(k)}}
if(CFG.out=='remove')for(const h in bnd)N[h].forEach((x,i)=>{if(ok[i]&&isFinite(x)&&(x<bnd[h][0]||x>bnd[h][1])){ok[i]=false;out++}});
if(CFG.miss=='drop')for(let i=0;i<n;i++)if(ok[i]&&used.some(h=>T[h]=='num'?!isFinite(N[h][i]):C[h][i]==='')){ok[i]=false;mis++}
const p=['missing values: '+(CFG.miss=='drop'?mis+' rows dropped':'filled with '+CFG.miss)];if(CFG.dd)p.push(dup+' duplicate rows removed');if(CFG.out=='cap')p.push(cap+' outlier values capped');if(CFG.out=='remove')p.push(out+' outlier rows removed');
return{ok,note:'<p class="tip">Cleaning applied: '+p.join('; ')+'.</p>'}}
$('#run').onclick=async()=>{if(!H.length){go('s1');return}const task=$('#task').value,t=$('#target').value;$('#err2').textContent='';loader(true,'Preparing data...');await tick();
try{task=='ts'?await runTS(t):await runML(task,t,[...$('#feat').selectedOptions].map(o=>o.value))}catch(e){$('#err2').textContent='Could not run: '+e.message;go('s4')}loader(false)};
const bd=(v,k)=>`<span class="badge ${v>=.8?'g':v>=.5?'y':'r'}">${f3(v)}</span>`;
const bdMape=v=>`<span class="badge ${v<10?'g':v<20?'y':'r'}">${f3(v)}</span>`;
function finish(msg,hd,rows,csv,drawFn){RES={drawFn,redraw:()=>RES.cur!=null&&$('#s5').classList.contains('on')&&RES.drawFn(RES.cur)};
$('#res').innerHTML=`<div>${msg}</div><div class="tw"><table><tr>${hd.map(h=>`<th>${esc(h)}</th>`).join('')}</tr>${rows.map((r,i)=>`<tr data-i="${i}">${r.map(c=>`<td>${c}</td>`).join('')}</tr>`).join('')}</table></div><p class="tip">Click a model row to see its charts.</p><button class="ghost" id="dl">Download results CSV</button> <button class="ghost" id="pdf">Download PDF report</button><div id="viz"></div>`;
$('#pdf').onclick=()=>print();$('#dl').onclick=()=>{const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([csv.map(r=>r.map(c=>'"'+String(c).replace(/"/g,'""')+'"').join(',')).join('\n')],{type:'text/csv'}));a.download='results.csv';a.click()};
$('#res').onclick=e=>{const r=e.target.closest('tr[data-i]');if(r)pick(+r.dataset.i)};go('s5');pick(0)}
function pick(i){RES.cur=i;RES.drawFn(i)}

async function runML(task,t,F){if(!F.length)throw Error('Select at least one feature column.');
const cl=applyClean([t,...F]);let idx=shuffle([...Array(n).keys()].filter(i=>cl.ok[i]&&(task=='reg'?isFinite(N[t]?.[i]):C[t][i]!==''))).slice(0,4000);
if(task=='reg'&&T[t]!='num')throw Error('Regression needs a numeric target.');if(idx.length<30)throw Error('Need at least 30 rows with a value in the target column.');
let L=[],K=0,Y;if(task=='reg')Y=i=>N[t][i];else{L=[...new Set(idx.map(i=>C[t][i]))].sort();K=L.length;if(K<2||K>15)throw Error('Classification needs 2 to 15 distinct target values (found '+K+').');Y=i=>L.indexOf(C[t][i])}
const cut=Math.floor(idx.length*.8),tr=idx.slice(0,cut),te=idx.slice(cut),dz=design(F,tr),Xtr=tr.map(dz.f),Xte=te.map(dz.f),ytr=tr.map(Y),yte=te.map(Y),sub=Xtr.slice(0,600),ysub=ytr.slice(0,600),
M=task=='reg'?REG:CLS,mt=(y,p)=>task=='reg'?regM(y,p,Xtr[0].length):clsM(y,p,K),key=task=='reg'?'R2':'F1',out=[];
for(const[name,fn]of Object.entries(M)){status('Training '+name+'...');await tick();
try{const m=fn(Xtr,ytr,{K});const pt=Xte.map(m.pred);out.push({name,te:mt(yte,pt),tr:mt(ysub,sub.map(m.pred)),pt,imp:m.imp,m})}catch(e){out.push({name,err:e.message,te:{[key]:-1e9}})}}
out.sort((a,b)=>b.te[key]-a.te[key]);const b=out[0],gap=b.tr[key]-b.te[key];
const msg=task=='reg'?`<b>${esc(b.name)}</b> fits best. R&sup2; = ${f3(b.te.R2)} means it explains about ${Math.max(0,Math.round(b.te.R2*100))}% of the variation in ${esc(t)} on unseen data; typical error is about ${fmt(b.te.RMSE)}.`:`<b>${esc(b.name)}</b> fits best. It classifies ${Math.round(b.te.Accuracy*100)}% of unseen rows correctly (F1 = ${f3(b.te.F1)}).`;
const crit=+$('#aR2').value||.7,sc=b.te[key],checks=[[sc>=crit?'pass':'fail',`Test ${key=='R2'?'R2':'F1'} of ${f3(sc)} ${sc>=crit?'meets':'is below'} your minimum of ${crit}.`],[gap>.15?'warn':'pass',gap>.15?`Possible overfitting: train score ${f3(b.tr[key])} vs test score ${f3(sc)}.`:'No sign of overfitting (train and test scores are close).'],[sc>.99?'warn':'pass',sc>.99?'The score is almost perfect. Check for a feature that gives away the target (data leakage).':'No data leakage signal from the score.'],[idx.length<100?'warn':'pass',idx.length<100?`Only ${idx.length} usable rows. Results may be unstable.`:`${idx.length} usable rows.`]];
if(task=='cls'){const ct={};idx.forEach(i=>ct[Y(i)]=(ct[Y(i)]||0)+1);const mn=Math.min(...Object.values(ct))/idx.length;checks.push([mn<.1?'warn':'pass',mn<.1?`Target is imbalanced (smallest class ${Math.round(mn*100)}%). Accuracy can mislead, so read F1.`:'Classes are reasonably balanced.'])}
const gd=b.imp?grp(dz.names,b.imp):null;LAST={model:b.name,sl:task=='reg'?'R2':'F1',sv:f3(sc),tl:'TOP DRIVER',tv:gd?gd[0][0]+' ('+Math.round(gd[0][1])+'%)':'n/a',status:stat(checks)};dash();
const hd=task=='reg'?['Model','R2 (test)','Adj R2','RMSE','MAE','MAPE %','R2 (train)']:['Model','Accuracy','Precision','Recall','F1','F1 (train)'];
const rows=out.map(o=>o.err?[esc(o.name),'failed: '+esc(o.err)]:task=='reg'?[esc(o.name),bd(o.te.R2),f3(o.te.AdjR2),f3(o.te.RMSE),f3(o.te.MAE),f3(o.te.MAPE),f3(o.tr.R2)]:[esc(o.name),bd(o.te.Accuracy),f3(o.te.Precision),f3(o.te.Recall),bd(o.te.F1),f3(o.tr.F1)]);
const csv=[hd,...out.map(o=>o.err?[o.name,'failed']:task=='reg'?[o.name,o.te.R2,o.te.AdjR2,o.te.RMSE,o.te.MAE,o.te.MAPE,o.tr.R2]:[o.name,o.te.Accuracy,o.te.Precision,o.te.Recall,o.te.F1,o.tr.F1])];
finish(msg+cl.note+chk(checks),hd,rows,csv,i=>{const o=out[i];if(o.err){$('#viz').innerHTML='';return}const c=cc(),nf=F.filter(h=>T[h]=='num'),wiHtml=task=='reg'&&nf.length&&o.m?'<h2 style="margin-top:14px">What-if scenarios</h2><label for="wf">Change this driver</label><select id="wf" style="max-width:260px">'+nf.map(h=>`<option>${esc(h)}</option>`).join('')+'</select><div id="wit"></div>':'';$('#viz').innerHTML=(task=='reg'?'<canvas id="c1"></canvas><canvas id="c2"></canvas>':`<p><b>Confusion matrix</b> (rows = actual, columns = predicted)</p>`+table(['',...L],o.te.cm.map((r,k)=>[L[k],...r])))+(o.imp?'<canvas id="c3" style="height:'+(40+Math.min(dz.names.length,10)*24)+'px"></canvas>':'')+wiHtml;
if(task=='reg'){const mn=Math.min(...yte,...o.pt),mx=Math.max(...yte,...o.pt);
plot($('#c1'),[{x:yte,y:o.pt,dot:1,c:c.p},{x:[mn,mx],y:[mn,mx],c:c.mu,dash:1}],{title:'Actual (x) vs predicted (y)'});
plot($('#c2'),[{x:o.pt,y:o.pt.map((v,k)=>yte[k]-v),dot:1,c:c.p}],{title:'Residuals (actual - predicted) vs predicted'})}
if(o.imp){const ord=grp(dz.names,o.imp).slice(0,10);bars($('#c3'),ord.map(e=>e[0]),ord.map(e=>e[1]),'Driver impact % (relative importance)')}
if(wiHtml){const wi=()=>{const h=$('#wf').value,P=k=>avg(te.map(r=>o.m.pred(dz.f(r,{h,k})))),b0=P(1),bv=BV(),cu=CUR();
$('#wit').innerHTML=table(['Change','Predicted '+t+' (average)','Change vs baseline','Business impact ('+cu+')'],[-20,-10,0,10,20].map(p=>{const v=P(1+p/100);return[(p>0?'+':'')+p+'%'+(p?'':' (baseline)'),f3(v),(v>=b0?'+':'')+f3(v-b0),cu+fmt((v-b0)*bv*n)]}))+'<p class="tip">Business impact = change in the average x value per unit x all '+n+' rows. Scenarios scale the chosen driver in the test rows. They show what the model expects, not proven cause and effect.</p>'};$('#wf').onchange=wi;wi()}})}

async function runTS(t){const d=$('#date').value,h=Math.max(1,+$('#hor').value||6);if(!d)throw Error('This file has no date column.');if(T[t]!='num')throw Error('Pick a numeric target to forecast.');
const cl=applyClean([t,d]);const mp=new Map();for(let i=0;i<n;i++){const ts=Date.parse(C[d][i]),v=N[t][i];if(cl.ok[i]&&isFinite(ts)&&isFinite(v)){const e=mp.get(ts)||[0,0];e[0]+=v;e[1]++;mp.set(ts,e)}}
const pts=[...mp.entries()].sort((a,b)=>a[0]-b[0]),xs=pts.map(p=>p[0]),a=pts.map(p=>p[1][0]/p[1][1]);if(a.length<12)throw Error('Need at least 12 dated rows.');
const gaps=xs.slice(1).map((v,i)=>v-xs[i]).sort((p,q)=>p-q),gd=gaps[gaps.length>>1]/864e5;
let m=+$('#period').value||(gd<=1.5?7:gd<=8?52:gd<=35?12:gd<=100?4:1);m=Math.max(1,Math.min(m,Math.floor(a.length/3)));
const nt=Math.max(3,Math.min(h,Math.floor(a.length*.25))),trn=a.slice(0,-nt),tst=a.slice(-nt),out=[];
for(const[name,fn]of Object.entries(TS)){status('Fitting '+name+'...');await tick();
try{if(name=='Seasonal Naive'&&m<2)throw Error('needs season length > 1');const p=fn(trn,nt,m);out.push({name,fn,pt:p,te:tsM(tst,p)})}catch(e){out.push({name,err:e.message,te:{RMSE:1e99}})}}
out.sort((p,q)=>p.te.RMSE-q.te.RMSE);const b=out[0],step_=gaps[gaps.length>>1],ft=Array.from({length:h},(_,i)=>xs[xs.length-1]+step_*(i+1));
let fb;try{fb=b.fn(a,h,m)}catch(e){fb=[]}const msg=`<b>${esc(b.name)}</b> forecasts best on the last ${nt} points: it misses by about ${f3(b.te.MAPE)}% on average (MAPE), RMSE ${fmt(b.te.RMSE)}. Season length used: ${m}. The shaded band is an approximate 95% range (+/-1.96 x RMSE). Forecast total for the next ${h} periods: ${CUR()}${fmt(fb.reduce((x,y)=>x+y,0)*BV())}.`;
const crit=+$('#aMAPE').value||15,checks=[[b.te.MAPE<=crit?'pass':'fail',`Test MAPE of ${f3(b.te.MAPE)}% ${b.te.MAPE<=crit?'is within':'is above'} your maximum of ${crit}%.`],[a.length<24?'warn':'pass',a.length<24?`Only ${a.length} dated points. Longer history gives safer forecasts.`:`${a.length} dated points.`],[m>1&&a.length<2*m?'warn':'pass',m>1&&a.length<2*m?'The series is shorter than 2 full seasons, so seasonal methods may be unreliable.':'Enough history for the season length used.']];
LAST={model:b.name,sl:'MAPE',sv:f3(b.te.MAPE)+'%',tl:'TREND',tv:fb.length?(fb[fb.length-1]>=a[a.length-1]?'Up':'Down'):'n/a',status:stat(checks)};dash();
const hd=['Model','MAE','RMSE','MAPE %','sMAPE %'],rows=out.map(o=>o.err?[esc(o.name),'failed: '+esc(o.err)]:[esc(o.name),f3(o.te.MAE),f3(o.te.RMSE),bdMape(o.te.MAPE),f3(o.te.sMAPE)]);
const csv=[hd,...out.map(o=>o.err?[o.name,'failed']:[o.name,o.te.MAE,o.te.RMSE,o.te.MAPE,o.te.sMAPE])],xl=v=>new Date(v).toISOString().slice(0,10);
finish(msg+cl.note+chk(checks),hd,rows,csv,i=>{const o=out[i];if(o.err){$('#viz').innerHTML='';return}const c=cc();let fc;try{fc=o.fn(a,h,m)}catch(e){fc=[]}const r=o.te.RMSE*1.96;
$('#viz').innerHTML='<canvas id="c1"></canvas><h2 style="margin-top:14px">Forecast table</h2>'+table(['Date','Forecast','Lower (approx)','Upper (approx)'],ft.map((x,k)=>[xl(x),f3(fc[k]),f3(fc[k]-r),f3(fc[k]+r)]))+'<p class="tip">Total forecast: '+CUR()+fmt(fc.reduce((p,q)=>p+q,0)*BV())+' (value per unit x forecast).</p>';
plot($('#c1'),[{x:xs,y:a,c:BLUE,n:'Actual'},{x:xs.slice(-nt),y:o.pt,c:TEAL,dash:1,n:'Test fit'},{x:ft,y:fc,c:c.p,n:'Forecast',lo:fc.map(v=>v-r),hi:fc.map(v=>v+r)}].map(s=>s.n=='Forecast'?{...s,x:[xs[xs.length-1],...ft],y:[a[a.length-1],...fc],lo:[a[a.length-1],...fc.map(v=>v-r)],hi:[a[a.length-1],...fc.map(v=>v+r)]}:s),{title:o.name+' - '+t,xl})})}
$('#dt').value=new Date().toISOString().slice(0,10);let PT;
addEventListener('beforeprint',()=>{$('#phead').innerHTML=`<h2>${esc($('#pj').value||'Analysis report')}</h2><p>Client: ${esc($('#cl').value||'-')} | Prepared by: ${esc($('#pb').value||'-')} | Date: ${esc($('#dt').value)} | Revision: ${esc($('#rv').value||'-')}</p><p>${esc($('#pr').value)}</p><p>File: ${esc(FN)} | Built by Rohit Chausali</p>`;PT=document.documentElement.dataset.theme;if(PT=='dark')theme('light')});
addEventListener('afterprint',()=>{if(PT=='dark')theme('dark')});
window.addEventListener('resize',()=>RES&&RES.redraw&&RES.redraw());
}
