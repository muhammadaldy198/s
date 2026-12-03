({readdirSync:rd,readFileSync:rf,writeFileSync:wf,mkdirSync:md}=require('fs'))
ERR='DIV/0! VALUE! REF! NAME? N/A NUM! CIRC!'.split` `
NAMES='SUM AVERAGE MIN MAX COUNT IF VLOOKUP INDEX MATCH CONCAT LEFT RIGHT LEN DATE YEAR MONTH DAY'.split` `
E=c=>{throw c}
Z=r=>{try{return G(r)}catch{}}
N=v=>v==null?0:+v
T=v=>v==null?'':v===+v?+v.toPrecision(15)+'':v===true?'TRUE':v===false?'FALSE':v
I=v=>Math.trunc(N(v))
W=v=>v.toLowerCase()
Y=(a,b)=>a===b||a===a+''&&b===b+''&&W(a)==W(b)
X=(a,b=a)=>{let o=[],A=a.charCodeAt(),B=b.charCodeAt(),r=+a.slice(1),R=+b.slice(1),h=R-r+1;for(;r<=R;r++)for(let c=A;c<=B;c++)o.push(String.fromCharCode(c)+r);o.w=B-A+1;o.h=h;return o}
L=(v,q,t,s=1)=>{let b=-1;for(let i=0;i<q.length;i+=s){let c=Z(q[i]);if(c==null||typeof c!=typeof v)continue;let x=c===c+''?(W(c)>W(v))-(W(c)<W(v)):c-v;if(!t){if(!x)return i/s}else if(t>0?x>0:x<0)break;else b=i}return b<0?-1:b/s}
U=(fi,...a)=>{
if(fi==5)return a[0]?a[1]:a[2]??false;
if(fi<5||fi==9){let ns=[],o='';for(let x of a){let R=x&&x.w;for(let r of R?x:[x]){let v=R?fi==4?Z(r):G(r):r;if(fi==9)o+=T(v);else if(R?v===+v:fi==4?v!==undefined&&!(v===v+''&&!isFinite(v)):(ns.push(N(v)),0))ns.push(fi==4?1:v)}}let s=ns.reduce((p,q)=>p+q,0);return fi==9?o:fi==4?ns.length:fi==0?s:fi==1?ns.length?s/ns.length:E(0):ns.length?(fi==2?Math.min:Math.max)(...ns):0}
if(fi==7){let q=a[0],r=I(a[1]),c=a[2]==null?1:I(a[2]);if(a[2]==null&&q.h==1&&q.w>1){c=r;r=1}if(r<1||c<1)E(1);if(r>q.h||c>q.w)E(2);return G(q[(r-1)*q.w+c-1])}
if(fi==6||fi==8){let v=a[0],q=a[1];if(v===undefined)E(4);if(fi==6){let col=I(a[2]);if(col<1)E(1);if(col>q.w)E(2);let i=L(v,q,a[3]==null||a[3]?1:0,q.w);return i<0?E(4):G(q[i*q.w+col-1])}let i=L(v,q,a[2]==null?1:Math.sign(I(a[2])));if(q.h>1&&q.w>1||i<0)E(4);return i+1}
if(fi<13){let t=T(a[0]),n=a[1]==null?1:I(a[1]);if(fi==12)return t.length;if(n<0)E(1);return fi==10?t.slice(0,n):t.slice(-n||t.length)}
if(fi==13){let y=I(a[0]),r=Date.UTC(y,I(a[1])-1,I(a[2]))/864e5+25569;return y<1900||y>9999||!(r>=61&&r<=2958465)?E(5):r}
let v=Math.floor(N(a[0]));if(!(v>=61&&v<=2958465))E(5);let d=new Date((v-25569)*864e5).toISOString(),i=[0,5,8][fi-14];return+d.slice(i,i+(fi<15?4:2))}
O=v=>/^[A-Z]\d+$/.test(v)?`G('${v}')`:v
Q=s=>s.replace(/IF\(([^,()]+),([^,()]+),([^,()]+)\)|[A-Z]\d+:[A-Z]\d+|(?<![\w+\-*/^%&<>=.])("[^"]*"|[A-Z]\d+|\d+)(<>|=)("[^"]*"|[A-Z]\d+|\d+)(?![\w+\-*/^%&<>=.])|"[^"]*"|0\^0|[A-Z]+\(|[A-Z]\d+|[A-Z]+|<=|>=|<>|--|\+{2}|[&^%=]/g,(m,i1,i2,i3,a,b,c)=>{
if(i1)return`(!!(${Q(i1)})?${Q(i2)}:${Q(i3)})`;if(b)return`${b=='='?'':'!'}Y(${O(a)},${O(c)})`;
if(m[0]=='"')return m;if(m=='0^0')return'0/0';
if(m.includes(':')){let[x,y]=m.split(':');return`X('${x}','${y}')`}
if(m.endsWith('(')){let fi=NAMES.indexOf(m.slice(0,-1));return fi>=0?`U(${fi},`:'E(3)('}
if(/\d/.test(m[1]))return`G('${m}')`;
if(/^[A-Z]/.test(m))return m=='TRUE'?'true':m=='FALSE'?'false':'E(3)';
return{'<>':'!=','--':'- -','++':'+ +','&':"+''+",'^':'**','%':'*.01','=':'=='}[m]||m})
G=r=>{if(S[r])E(6);let v=M[r];if(v!==undefined){if(Array.isArray(v))throw v[0];return v}let c=C[r];if(c===undefined)return;S[r]=1;try{v=c[0]=='='?eval(Q(c.slice(1).replace(/\$/g,''))):c[0]=="'"?c.slice(1):c=='TRUE'?true:c=='FALSE'?false:isNaN(c)?c:+c;if(typeof v=='number'&&!isFinite(v))E(c.includes('/')?0:v!=v&&!c.includes('^')?1:5);delete S[r];return M[r]=v}catch(x){delete S[r];M[r]=[x];throw x}}
for(d of rd('/input')){C={};M={};S={};o='';for(l of rf('/input/'+d+'/workbook.txt','utf8').split('\n'))if(l){[i,c]=l.split('\t');C[i]=c}for(r in C)if(C[r][0]=='='){try{v=G(r);o+=r+'\t'+(v===undefined?0:v===true?'TRUE':v===false?'FALSE':v===v+''?'"'+v+'"':v)+'\n'}catch(x){o+=r+'\t#'+ERR[x]+'\n'}}md('/output/'+d);wf('/output/'+d+'/values.txt',o)}
