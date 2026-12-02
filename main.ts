// Tiny spreadsheet evaluator for make.fun's formula subset.
import{mkdirSync as mk,readdirSync as rd,readFileSync as rf,writeFileSync as wf}from'node:fs';
const{MAKEFUN_INPUT_DIR:I='/input',MAKEFUN_OUTPUT_DIR:O='/output'}=process.env;const[eV,eD,eN,eR,eA,eM,eC]='#VALUE! #DIV/0! #NUM! #REF! #N/A #NAME? #CIRC!'.split(' ').map(e=>({e}));
const tn=v=>typeof v==='number',ts=v=>typeof v==='string',tb=v=>typeof v==='boolean';const iE=v=>v&&typeof v==='object'&&ts(v.e),fin=x=>{if(!isFinite(x))throw eN;return x},rk=v=>tn(v)?0:ts(v)?1:2,df=v=>tn(v)?0:ts(v)?'':false;
const NT=/^\s*([+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?)\s*(%?)\s*$/;const tN=v=>{if(tn(v))return v;if(v===null)return 0;if(iE(v))throw v;if(tb(v))return v?1:0;const m=NT.exec(v);if(!m)throw eV;const n=Number(m[1]);return m[2]==='%'?n/100:n};
const tT=v=>{if(ts(v))return v;if(v===null)return '';if(iE(v))throw v;if(tb(v))return v?'TRUE':'FALSE';return String(Number(v.toPrecision(15)))};const tB=v=>tb(v)?v:v===null?false:tn(v)?v!==0:(u=>u==='TRUE'?true:u==='FALSE'?false:(()=>{throw eV})())(v.toUpperCase());
const ord=(a,b)=>{if(a===null)a=df(b);if(b===null)b=df(a);const x=rk(a),y=rk(b);if(x!==y)return x<y?-1:1;if(x===1)a=a.toLowerCase(),b=b.toLowerCase();return a<b?-1:a>b?1:0};const TOK=/\s*(?:(\d+(?:\.\d+)?)|("(?:[^"]|"")*")|(\$?[A-Z]\$?\d+(?::\$?[A-Z]\$?\d+)?)(?![\w.(])|([A-Za-z_][\w.]*)|(<>|<=|>=|[-+*/^&=<>%(),]))/y;
const co=s=>[s.charCodeAt(0)-64,+s.slice(1)];let RF=[];
function ps(src){const ts=[];let at=0;while(at<src.length&&src.slice(at).trim()){TOK.lastIndex=at;const m=TOK.exec(src);at=TOK.lastIndex;ts.push(m[1]!=null?['n',+m[1]]:m[2]!=null?['s',m[2].slice(1,-1).replaceAll('""','"')]:m[3]!=null?['r',m[3].replaceAll('$','')]:m[4]!=null?['w',m[4].toUpperCase()]:['o',m[5]])}
let i=0;const isO=v=>ts[i]&&ts[i][0]==='o'&&ts[i][1]===v;
const bin=(nx,ops)=>()=>{let a=nx();while(ops.some(isO)){const op=ts[i++][1];a=['b',op,a,nx()]}return a};
function prim(){const t=ts[i++];if(t[0]==='r'){const p=t[1].split(':'),a=co(p[0]);let nd;if(!p[1])nd=['r',a[0],a[1]];else{const b=co(p[1]);nd=['g',Math.min(a[0],b[0]),Math.min(a[1],b[1]),Math.max(a[0],b[0]),Math.max(a[1],b[1])]}RF.push(nd);return nd}
if(t[0]==='w'){if(isO('(')){i++;const g=[];while(!isO(')')){g.push(cmp());if(isO(','))i++;else break}i++;return['f',t[1],g]}return t[1]==='TRUE'?['l',true]:t[1]==='FALSE'?['l',false]:['x']}
if(t[0]==='o'){const e=cmp();i++;return e}return['l',t[1]]}
const un=()=>isO('-')||isO('+')?['n',ts[i++][1],un()]:prim();const pct=()=>{let a=un();while(isO('%')){i++;a=['%',a]}return a};
const cmp=bin(bin(bin(bin(bin(pct,['^']),['*','/']),['+','-']),['&']),['=','<>','<','>','<=','>=']);return cmp()}
const cn=s=>s[0]==="'"?s.slice(1):s==='TRUE'?true:s==='FALSE'?false:/^-?\d+(\.\d+)?$/.test(s)?+s:s;for(const id of rd(I)){const at={},F=[];
for(const line of rf(`${I}/${id}/workbook.txt`,'utf8').split('\n'))if(line){const t=line.indexOf('\t'),ref=line.slice(0,t),ct=line.slice(t+1),[c,r]=co(ref),f=ct[0]==='=';
const cl=[c,r,ref,f,f?(RF=[],ps(ct.slice(1))):0,f?undefined:cn(ct),RF];at[r*32+c]=cl;if(f)F.push(cl)}
for(const f of F){const out=new Set();for(const x of f[6]){if(x[0]==='r'){const g=at[x[2]*32+x[1]];if(g&&g[3])out.add(g)}else for(const g of F)if(g[0]>=x[1]&&g[0]<=x[3]&&g[1]>=x[2]&&g[1]<=x[4])out.add(g)}f[6]=out}
const cy=new Set();for(const f of F){const sn=new Set(),st=[...f[6]];while(st.length){const x=st.pop();if(x===f){cy.add(f);break}if(sn.has(x))continue;sn.add(x);st.push(...x[6])}}
const cV=(c,r)=>{const x=at[r*32+c];if(!x)return null;if(x[3]&&x[5]===undefined&&!cy.has(x)){try{const v=ev(x[4]);x[5]=v===null?0:v}catch(e){x[5]=e}}return cy.has(x)?eC:x[5]};const gv=(c,r)=>{const v=cV(c,r);if(iE(v))throw v;return v};
const ro=n=>n[0]==='g'?n:n[0]==='r'?['g',n[1],n[2],n[1],n[2]]:null;const cs=q=>{const o=[];for(let r=q[2];r<=q[4];r++)for(let c=q[1];c<=q[3];c++)o.push(cV(c,r));return o};
const nm=a=>{const o=[];for(const g of a){const q=ro(g);if(q){for(const v of cs(q)){if(iE(v))throw v;if(tn(v))o.push(v)}}else o.push(tN(ev(g)))}return o};
const lk=(v,list,t)=>{let f=-1,k=0;const rv=rk(v);for(const x of list){if(x!==null&&!iE(x)&&rk(x)===rv){const o=ord(x,v);if(t===0){if(o===0)return k}else if(t===1?o<=0:o>=0)f=k;else break}k++}return f};
const ct=(a,lo,hi)=>a.length>=lo&&a.length<=hi,wi=n=>Math.trunc(tN(ev(n))),sm=x=>x.reduce((s,v)=>s+v,0);const lq=a=>{const v=ev(a[0]);if(v===null)throw eA;const q=ro(a[1]);if(!q)throw eV;return[v,q]};
const sd=(a,left)=>{if(!ct(a,1,2))throw eV;const t=tT(ev(a[0])),n=a[1]?wi(a[1]):1;if(n<0)throw eV;return left?t.slice(0,n):n===0?'':t.slice(-n)};const pt=(a,k)=>{if(!ct(a,1,1))throw eV;const n=Math.floor(tN(ev(a[0])));if(n<61||n>2958465)throw eN;const d=new Date((n-25569)*864e5);return[d.getUTCFullYear(),d.getUTCMonth()+1,d.getUTCDate()][k]};
const FN={SUM:a=>fin(sm(nm(a))),AVERAGE:a=>{const x=nm(a);if(!x.length)throw eD;return fin(sm(x)/x.length)},MIN:a=>{const x=nm(a);return x.reduce((m,v)=>v<m?v:m,x.length?x[0]:0)},MAX:a=>{const x=nm(a);return x.reduce((m,v)=>v>m?v:m,x.length?x[0]:0)},COUNT:a=>{let n=0;for(const g of a){const q=ro(g);if(q){for(const v of cs(q))if(tn(v))n++;continue}try{const v=ev(g);if(tn(v)||tb(v))n++;else if(ts(v)){tN(v);n++}}catch{}}return n},IF:a=>{if(!ct(a,2,3))throw eV;return tB(ev(a[0]))?ev(a[1]):a[2]?ev(a[2]):false},
VLOOKUP:a=>{if(!ct(a,3,4))throw eV;const[v,q]=lq(a);const col=wi(a[2]),ap=a[3]?tB(ev(a[3])):true;if(col<1)throw eV;if(col>q[3]-q[1]+1)throw eR;const k=lk(v,cs(['g',q[1],q[2],q[1],q[4]]),ap?1:0);if(k<0)throw eA;return gv(q[1]+col-1,q[2]+k)},
INDEX:a=>{if(!ct(a,2,3))throw eV;const q=ro(a[0]);if(!q)throw eV;let row=wi(a[1]),col=1;if(a[2])col=wi(a[2]);else if(q[2]===q[4]&&q[3]>q[1]){col=row;row=1}if(row<1||col<1)throw eV;if(row>q[4]-q[2]+1||col>q[3]-q[1]+1)throw eR;return gv(q[1]+col-1,q[2]+row-1)},
MATCH:a=>{if(!ct(a,2,3))throw eV;const[v,q]=lq(a);let t=1;if(a[2])t=Math.sign(wi(a[2]));if(q[2]!==q[4]&&q[1]!==q[3])throw eA;const k=lk(v,cs(q),t);if(k<0)throw eA;return k+1},
CONCAT:a=>{let s='';for(const g of a){const q=ro(g);for(const v of q?cs(q):[ev(g)])s+=tT(v)}return s},LEFT:a=>sd(a,true),RIGHT:a=>sd(a,false),LEN:a=>{if(!ct(a,1,1))throw eV;return tT(ev(a[0])).length},DATE:a=>{if(!ct(a,3,3))throw eV;const[y,m,d]=a.map(wi);if(y<1900||y>9999)throw eN;const s=Date.UTC(y,m-1,d)/864e5+25569;if(s<61||s>2958465)throw eN;return s},YEAR:a=>pt(a,0),MONTH:a=>pt(a,1),DAY:a=>pt(a,2)};
function ev(n){const k=n[0];if(k==='l')return n[1];if(k==='r')return gv(n[1],n[2]);if(k==='g'||k==='x')throw k==='g'?eV:eM;
if(k==='n')return n[1]==='+'?ev(n[2]):(x=>x===0?0:-x)(tN(ev(n[2])));if(k==='%')return tN(ev(n[1]))/100;
if(k==='f'){const f=FN[n[1]];if(!f)throw eM;return f(n[2])}
const op=n[1];let a,b;try{a=ev(n[2])}catch(e){a=e}try{b=ev(n[3])}catch(e){b=e}
if(op==='&')return tT(a)+tT(b);
if('+-*/^'.includes(op)){const x=tN(a),y=tN(b);if(op==='/'){if(y===0)throw eD;return fin(x/y)}if(op==='^'){if(x===0&&y===0)throw eN;if(x===0&&y<0)throw eD;const p=x**y;if(p!==p)throw eN;return fin(p)}return fin({'+':x+y,'-':x-y,'*':x*y}[op])}
if(iE(a))throw a;if(iE(b))throw b;const o=ord(a,b);return{'=':o===0,'<>':o!==0,'<':o<0,'>':o>0,'<=':o<=0,'>=':o>=0}[op]}
mk(`${O}/${id}`,{recursive:true});wf(`${O}/${id}/values.txt`,F.map(x=>{const v=cV(x[0],x[1]);return`${x[2]}\t${iE(v)?v.e:tb(v)?v?'TRUE':'FALSE':ts(v)?JSON.stringify(v):String(v)}\n`}).join(''))}
