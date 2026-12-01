const fs=require('fs');
const E=c=>({e:c}),IE=v=>v&&v.e!==undefined,EC='#DIV/0! #VALUE! #REF! #NAME? #N/A #NUM! #CIRC!'.split(' ');
const IN=process.env.MAKEFUN_INPUT_DIR||'/input',OUT=process.env.MAKEFUN_OUTPUT_DIR||'/output',D0=Date.UTC(1899,11,30),C='ABCDEFGHIJKLMNOPQRSTUVWXYZ';
const N=v=>{if(v==null)return 0;if(typeof v=='number')return v;if(typeof v=='boolean')return+v;let s=v.trim();if(!/^[+-]?(\d*\.?\d+)(e[+-]?\d+)?%?$/i.test(s))throw E(1);let p=s.endsWith('%');return p?+s.slice(0,-1)/100:+s;};
const T=v=>{if(v==null||typeof v=='string')return v||'';return typeof v=='boolean'?(v?'TRUE':'FALSE'):''+ +v.toPrecision(15);};
const B=v=>{if(typeof v!='string')return !!v;let s=v.toLowerCase();if(s=='true'||s=='false')return s=='true';throw E(1);};
const R=v=>v==null?-1:typeof v=='number'?0:typeof v=='string'?1:2;
function cmp(a,b){let x=R(a),y=R(b);if(x<0)x=y;if(y<0)y=x;if(x<0)x=y=0;let u=a===null?[0,'',false][x]:a,w=b===null?[0,'',false][y]:b;if(x!=y)return x<y?-1:1;if(x==1){u=u.toLowerCase();w=w.toLowerCase();}return u<w?-1:u>w?1:0;}
function tok(s){let t=[],m,R=/\s+|(\d*\.?\d+)|"((?:""|[^"])*)"|\$?([A-Za-z])\$?(\d+)|([A-Za-z]\w*)|(<[=>]|>[=]?|.)/g;while(m=R.exec(s)){if(m[1])t.push(['n',+m[1]]);else if(m[2]!=null)t.push(['s',m[2].replace(/""/g,'"')]);else if(m[3])t.push(['r',m[3].toUpperCase().charCodeAt(0)-65,+m[4]]);else if(m[5])t.push(['w',m[5].toUpperCase()]);else if(m[6])t.push(['o',m[6]]);}return t;}
function parse(s){let K=tok(s),p=0;const P={'=':1,'<>':1,'<':1,'>':1,'<=':1,'>=':1,'&':2,'+':3,'-':3,'*':4,'/':4,'^':5};
function pr(){let t=K[p++];if(!t)return['m'];if(t[0]=='n'||t[0]=='s')return t;
if(t[0]=='o'&&t[1]=='('){let e=ex(0);p++;return e;}
if(t[0]=='r'){if(K[p]&&K[p][1]==':'){p++;return['g',t,K[p++]];}return t;}
if(t[0]=='w'){if(t[1]=='TRUE'||t[1]=='FALSE')return['b',t[1]=='TRUE'];if(K[p]&&K[p][1]=='('){p++;let a=[];while(K[p]&&K[p][1]!=')'){a.push(ex(0));if(K[p]&&K[p][1]==',')p++;}p++;return['f',t[1],a];}return['m'];}return['m'];}
function un(){let t=K[p];if(t&&t[0]=='o'&&'-+'.includes(t[1])){p++;return[t[1],un()];}let e=pr();while(K[p]&&K[p][1]=='%'){p++;e=['%',e];}return e;}
function ex(m){let l=un();for(;;){let t=K[p];if(!t)break;let q=P[t[1]];if(!(q>=m))break;p++;l=['o',t[1],l,ex(q+1)];}return l;}
return ex(0);}
function run(id){
let txt=fs.readFileSync(IN+'/'+id+'/workbook.txt','utf8'),cells={},ord=[];
for(let ln of txt.split('\n')){if(!ln)continue;let[ref,ct]=ln.split('\t');
if(ct[0]=='='){cells[ref]=parse(ct.slice(1));ord.push(ref);continue;}
let o=ct[0]=="'"?ct.slice(1):ct=='TRUE'?true:ct=='FALSE'?false:/^-?\d+(\.\d+)?$/.test(ct)?+ct:ct;cells[ref]=o;}
function RG(n){let o=[];for(let i=1;i<3;i++)o.push(Math.min(n[1][i],n[2][i]),Math.max(n[1][i],n[2][i]));return o;}
function refsOf(n,o){if(!Array.isArray(n))return;let k=n[0];
if(k=='r')o.add(C[n[1]]+n[2]);
else if(k=='g'){let[a,b,c,d]=RG(n);for(let r=c;r<=d;r++)for(let q=a;q<=b;q++)o.add(C[q]+r);}
else if(k=='f')for(let q of n[2])refsOf(q,o);
else for(let x of n.slice(1))refsOf(x,o);}
let adj=new Map();
for(let k of ord){let s=new Set();refsOf(cells[k],s);adj.set(k,new Set([...s].filter(q=>Array.isArray(cells[q]))));}
let cyc={};
for(let k of adj.keys()){let s=[...adj.get(k)],n={};while(s.length){let x=s.pop();if(x==k){cyc[k]=1;break;}if(n[x])continue;n[x]=1;s.push(...adj.get(x));}}
let memo={};
function val(ref){let c=cells[ref];if(c==null)return null;if(!Array.isArray(c))return c;if(cyc[ref])throw E(6);let v=memo[ref];if(v!==undefined)return v;v=ev(c);memo[ref]=v;return v;}
function VC(ref){try{return val(ref)}catch(e){return e}}
function RI(n){if(n[0]=='r')return[[VC(C[n[1]]+n[2])],1,1];
if(n[0]=='g'){let[a,b,c,d]=RG(n),cs=[];for(let r=c;r<=d;r++)for(let q=a;q<=b;q++)cs.push(VC(C[q]+r));return[cs,d-c+1,b-a+1];}
return null;}
function lookup(v,cs,ty,st){let b=-1,j=0;for(let i=0;i<cs.length;i+=st||1,j++){let c=cs[i];if(IE(c)||R(c)!=R(v))continue;let k=cmp(c,v);if(!ty){if(!k)return j;}else if(k*ty>0)break;else b=j;}return b;}
function NA(a){return Math.trunc(N(ev(a)));}
function IT(a,f,g,k){for(let q of a){let r=RI(q);if(r)for(let v of r[0]){if(IE(v)){if(k)continue;throw v;}f(v);}else{let v;try{v=ev(q)}catch(e){if(k)continue;throw e;}g(v);}}}
const AR={SUM:199,AVERAGE:199,MIN:199,MAX:199,COUNT:199,CONCAT:199,IF:203,VLOOKUP:304,INDEX:203,MATCH:203,LEFT:102,RIGHT:102,LEN:101,DATE:303,YEAR:101,MONTH:101,DAY:101};
function call(n){let a=n[2],F=n[1],w=AR[F];if(!w)throw E(3);if(a.length<(w/100|0)||a.length>w%100)throw E(1);
if(F=='SUM'||F=='AVERAGE'||F=='MIN'||F=='MAX'||F=='COUNT'){let s=[],c=0,k=F=='COUNT';IT(a,v=>{if(typeof v=='number'){s.push(v);c++;}},v=>{let m;try{m=N(v)}catch(e){if(!k)throw e;return;}s.push(m);c++;},+k);
if(F=='COUNT')return c;
if(F=='SUM'){let t=0;for(let x of s){t+=x;if(!isFinite(t))throw E(5);}return t;}
if(F=='AVERAGE'){if(!s.length)throw E(0);let t=0;for(let x of s)t+=x;if(!isFinite(t))throw E(5);return t/s.length;}
return F=='MIN'?(s.length?Math.min(...s):0):(s.length?Math.max(...s):0);}
if(F=='IF'){let b=B(ev(a[0]));return b?ev(a[1]):(a.length>2?ev(a[2]):false);}
if(F=='VLOOKUP'||F=='MATCH'){let v=ev(a[0]);if(v===null)throw E(4);let t=RI(a[1]);if(!t)throw E(1);
if(F=='MATCH'){let ty=a.length>2?NA(a[2]):1;ty=Math.sign(ty);if(t[1]>1&&t[2]>1)throw E(4);let ix=lookup(v,t[0],ty);if(ix<0)throw E(4);return ix+1;}
let col=NA(a[2]);let ap=a.length>3?B(ev(a[3])):true;if(col<1)throw E(1);if(col>t[2])throw E(2);let ix=lookup(v,t[0],ap?1:0,t[2]);if(ix<0)throw E(4);return t[0][ix*t[2]+col-1];}
if(F=='INDEX'){let t=RI(a[0]);if(!t)throw E(1);let r=NA(a[1]);let c=a.length>2?NA(a[2]):1;if(a.length==2&&t[1]==1&&t[2]>1){c=r;r=1;}if(r<1||c<1)throw E(1);if(r>t[1]||c>t[2])throw E(2);return t[0][(r-1)*t[2]+c-1];}
if(F=='CONCAT'){let o='';IT(a,v=>{o+=T(v);},v=>{o+=T(v);});return o;}
if(F=='LEFT'||F=='RIGHT'||F=='LEN'){let s=T(ev(a[0]));if(F=='LEN')return s.length;let m=a.length>1?NA(a[1]):1;if(m<0)throw E(1);return F=='LEFT'?s.slice(0,m):(m>=s.length?s:s.slice(s.length-m));}
if(F=='DATE'){let v=a.map(NA),y=v[0],sr=Math.round((Date.UTC(y,v[1]-1,v[2])-D0)/864e5);if(y<1900||y>9999||!isFinite(sr)||sr<61||sr>2958465)throw E(5);return sr;}
if(F=='YEAR'||F=='MONTH'||F=='DAY'){let z=Math.floor(N(ev(a[0])));if(!isFinite(z)||z<61||z>2958465)throw E(5);let dt=new Date(D0+z*864e5);return F=='YEAR'?dt.getUTCFullYear():F=='MONTH'?dt.getUTCMonth()+1:dt.getUTCDate();}}
function ev(n){let k=n[0];
if(k=='n'||k=='s'||k=='b')return n[1];
if(k=='m')throw E(3);
if(k=='r')return val(C[n[1]]+n[2]);
if(k=='g')throw E(1);
if(k=='f')return call(n);
if(k=='o'){let l=ev(n[2]),r=ev(n[3]),op=n[1];
if(op=='&')return T(l)+T(r);
let q=['=','<>','<','>','<=','>='].indexOf(op);if(q>=0){let c=cmp(l,r);return[c==0,c!=0,c<0,c>0,c<=0,c>=0][q];}
let x=N(l),y=N(r);
if(op=='/'&&y===0)throw E(0);if(op=='^'&&x===0&&y===0)throw E(5);if(op=='^'&&x===0&&y<0)throw E(0);
let z={'+':x+y,'-':x-y,'*':x*y,'/':x/y,'^':Math.pow(x,y)}[op];if(!isFinite(z))throw E(5);return z===0?0:z;}
if(k=='+')return ev(n[1]);let a=N(ev(n[1]));return k=='-'?-a||0:a/100;}
let F=v=>v===null?'0':IE(v)?EC[v.e]:typeof v=='number'?v||0:typeof v=='string'?JSON.stringify(v):v?'TRUE':'FALSE';
let out=ord.map(ref=>ref+'\t'+F(VC(ref)));
fs.mkdirSync(OUT+'/'+id,{recursive:true});
fs.writeFileSync(OUT+'/'+id+'/values.txt',out.join('\n')+'\n');}
for(let i=1;i<11;i++)run('i0'+(i<10?'0'+i:10));
