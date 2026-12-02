import f from'fs'
let{MAKEFUN_INPUT_DIR:I='/input',MAKEFUN_OUTPUT_DIR:O='/output'}=process.env,m=Math,U=(s,d=' ')=>s.split(d),
E=(i=1)=>{throw i.e?i:{e:'#'+U('DIV/0! VALUE! REF! NAME? N/A NUM! CIRC!')[i]}},
K=x=>x-x==0?x:E(5),Q=v=>'nsb'.search((typeof v)[0]),X=v=>v?.e?E(v):v,C=n=>n>=61&n<2958466?n|0:E(5),l=x=>x.toLowerCase?.()??x,
A=(x,[a,b,c=a,d=b]=x.match(/[A-Z]|\d+/g).map(y=>+y||parseInt(y,36)-9))=>[a<c?a:c,b<d?b:d,a>c?a:c,b>d?b:d],
N=v=>Q(v)==1?(v=/^\s*([+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?)\s*(%?)\s*$/i.exec(v))?v[1]/(v[4]?100:1):E():+v,
S=v=>!Q(v)?+v.toPrecision(15)+'':Q(v)>1?v?'TRUE':'FALSE':v??'',
B=(v,e=1)=>Q(v)==1?(v=l(v))=='false'?!1:v=='true'||E(e):!!v,Z=g=>g?m.trunc(N(g())):1,
D=(a,b,c)=>a===b?0:(c=[0,'',!1][Q(a??b)],a??=c,b??=c,Q(a)-Q(b)||(a=l(a),b=l(b),(a>b)-(a<b))),
H=(o,a,b,x=a(),y)=>o<'&'?N(x)/100:o<'*'?S(x)+S(b()):o>'9'&o<'A'?o.includes('<=>'[1+m.sign(D(x,b()))]):(x=N(x),y=N(b()),K(o>'/'?!x&y<=0?E(y?0:5):x**y:o=='/'&!y?E(0):eval('x'+o+'y')))
for(let d of f.readdirSync(I)){let M={},L={},W={},o,u,t,c,r,w='',
G=(k,x=M[k])=>{try{return x?.call?M[k]=x()??0:x??null}catch(e){return M[k]=e}},
R=([x,y,z,w],f=G,o=[],c)=>{for(;y<=w;y++)for(c=x;c<=z;c++)o.push(f(y*32+c));return o},
F=(w,a,[b,j,k,q]=a,i,x,y,z,h,r,c,v,n=0,t)=>{i=U('year month day len date left right if index match vlookup sum average min max count concat').indexOf(w);i<0&&E(3);i<11&&(n=a.length-'11113112223'[i],n>(i>4)|n<0)&&E()
if(i==15){for(x of a)try{x.q?R(x.q).map(v=>n+=!Q(v)):(N(x()??E()),n++)}catch{}return n}
return i<3?+U(new Date((C(N(b()))-25569)*864e5).toJSON(),/\D/)[i]:i<4?S(b()).length:i<5?([y,h,r]=a.map(Z),y<1900|y>9999?E(5):C(Date.UTC(y,h-1,r)/864e5+25569)):i<7?(t=S(b()),n=Z(j),n<0?E():n?t.slice(...i>5?[-n]:[0,n]):''):i<8?B(b())?j():k?k():!1:i<11?(i>8&&(v=b()??E(4)),[x,y,z,h]=(i<9?b:j).q||E(),r=i<9?Z(j):-1,c=Z(k),i<9?(!k&y==h&z>x&&(c=r,r=1),r<1|c<1?E():--r>h-y|--c>z-x&&E(2)):(i-9?(t=q?B(q()):1,c<1?E():--c>z-x&&E(2),z=x):(y-h&&x-z&&E(4),t=c),R([x,y,z,h]).some((u,p)=>Q(u)==Q(v)&&(n=D(u,v),!n?(r=p,!t):t*n>0||t&&(r=p,0))),r<0&&E(4)),i-9?X(G((y+r)*32+x+c)):r+1):(x=a.flatMap(y=>y.q?R(y.q).filter(v=>!Q(X(v))|i>15):i>15?y():N(y())),i>15?x.map(S).join(''):(n=x.length)?i<13?K(eval('0+'+x.join('+'))/(i-11?n:1)):m[i>13?'max':'min'](...x):i-12?0:E(0))},
P=(s,y,t=s.match(/("[^"]*")+|[$\w.:]+|<>|<=|>=|\S/g),i=0,k=v=>t[i]==v&&++i,e=(p=0,u,a,r,g)=>{if(p>5){u=t[i++];if(u>'@'&&k('(')){for(a=[];!k(')');k(','))a.push(e());return()=>F(l(u),a)}return u=='+'?e(6).bind():u=='-'?(a=e(6),()=>-N(a())||0):u=='('?[e(),i++][0]:/^\$?[A-Z]\$?[1-9]\d?\d?(:|$)/.test(u)?(r=A(u),g=/:/.test(u)?()=>E():()=>X(G(r[1]*32+r[0])),y.push(g.q=r),g):()=>+u==u?+u:u<'#'?u.slice(1,-1).replace(/""/g,'"'):B(u,3)}
for(a=e(p+1);U('<=>=<> & +- */ ^ %')[p].includes(t[i]);)a=H.bind(0,t[i++],a,p<5&&e(p+1));return a})=>e()
for(t of U(''+f.readFileSync(`${I}/${d}/workbook.txt`),'\n'))if(t)[u,t]=U(t,'\t'),[c,r]=A(u),c+=r*32,M[c]=t[0]=='='?(W[c]=u,P(t.slice(1),L[c]=[])):t[0]=="'"?t.slice(1):/^-?\d+(\.\d+)?$/.test(t)?+t:t=='TRUE'||t!='FALSE'&&t
for(c in L)for(u of o=new Set([+c]))L[u].map(q=>R(q,g=>g==c?M[c]=()=>E(6):L[g]&&o.add(g)))
f.mkdirSync(o=`${O}/${d}`,{recursive:!0});for(c in L)t=G(c),w+=`${W[c]}\t${t.e||(Q(t)>1?S(t):JSON.stringify(t))}\n`
f.writeFileSync(o+'/values.txt',w)}