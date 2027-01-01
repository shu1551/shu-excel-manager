// シフト表（turbo-shift）の計算。画面と、裏で動く計算役の両方が読む
// マス: 0 空き・1〜N 勤務・N+1 休み・9 そのほかの字（有休・研修など。勤務に数えず、動かさない）
// D.K[k-1]={n:字,a:次の日は休みか}・D.need[日][k] 人数・D.want[人][日] 希望・D.people[人]={n,ng:[できない勤務],run,last}・D.rule={max,off}・D.ake 明けの字
const HARD=400;
function prep(D){ D.N=D.K.length;D.R=D.N+1;D.A=[false,...D.K.map(k=>!!k.a),false,...Array(9).fill(false)];D.people.forEach(p=>{p.no=[];p.ng.forEach(k=>p.no[k]=true);p.nt=D.K.some((k,i)=>k.a&&!p.no[i+1]);});return D; }
// 組み直しても動かさないマスか。9 の字と、確定の鍵（D.lock）の付いたマスは、いつでも動かさない。keep なら入っているマス全部
const kept=(D,G0,keep,p,d)=>G0[p][d]==9||(G0[p][d]>0&&!!(keep||(D.lock&&D.lock[p][d])));
// 休みの日数。明けの字を使う表では、明けの日は休みに数えない
function offs(D,p,r){ let n=0,last=D.people[p].last;for(const v of r){if(v>D.N&&!(D.ake&&D.A[last]&&v==D.R))n++;last=v;}return n; }
function rowCost(D,p,r,avg){ const P=D.people[p],W=D.want[p],N=D.N,X=D.rule.max; let c=0,run=P.run,last=P.last,n=0;
 for(let d=0;d<r.length;d++){const v=r[d],w=v>0&&v<=N; if(w){if(++run>X)c+=HARD;if(D.A[last])c+=HARD;else if(last<=N&&last>v)c+=8;if(P.no[v])c+=HARD;if(D.A[v])n++;}else run=0; if(W[d]&&v!=9&&W[d]!=v)c+=60; last=v;}
 const o=offs(D,p,r),s=Math.max(0,D.rule.off-o); c+=s*s*40+(o-avg.off)**2*3; if(P.nt)c+=(n-avg.night)**2*8; return c; }
function hard(D,p,r){ const P=D.people[p];let h=0,run=P.run,last=P.last;for(const v of r){if(v>0&&v<=D.N){if(++run>D.rule.max)h++;if(D.A[last])h++;if(P.no[v])h++;}else run=0;last=v;}return h; }
// 下組み。2 人のマスを入れ替えながら良くしていく（画面に途中を見せる）
function makeSolver(D,G0,keep,rnd=Math.random){ const N=D.people.length,M=D.days.length,R=D.R,ri=n=>Math.floor(rnd()*n),fix=G0.map((r,p)=>r.map((v,d)=>kept(D,G0,keep,p,d)));
 let work=0,night=0;for(const n of D.need)for(let k=1;k<=D.N;k++){work+=n[k];if(D.A[k])night+=n[k];}
 const avg={off:(N*M-work-(D.ake?night:0))/N,night:night/Math.max(1,D.people.filter(p=>p.nt).length)},order=[...D.K.keys()].map(k=>k+1).sort((a,b)=>D.A[b]-D.A[a]||a-b);
 let best=null,bc=1/0,G,C,cost;
 function start(){ G=G0.map((r,p)=>r.map((v,d)=>fix[p][d]?v:R));
  for(let d=0;d<M;d++){const free=[];for(let p=0;p<N;p++)if(!fix[p][d])free.push(p);for(let i=free.length-1;i>0;i--){const j=ri(i+1);[free[i],free[j]]=[free[j],free[i]];}
   for(const k of order){let n=D.need[d][k];for(let p=0;p<N;p++)if(fix[p][d]&&G[p][d]==k)n--;while(n-->0&&free.length){const i=Math.max(0,free.findIndex(p=>!D.people[p].no[k]));G[free.splice(i,1)[0]][d]=k;}}}
  C=G.map((r,p)=>rowCost(D,p,r,avg));cost=C.reduce((a,b)=>a+b,0);if(cost<bc){bc=cost;best=G.map(r=>r.slice());} }
 function step(T){ const L=rnd()<.6?1:2+ri(4),a=ri(M),b=Math.min(M,a+L),i=ri(N);let j=ri(N-1);if(j>=i)j++; let dif=false;
  for(let d=a;d<b;d++){if(fix[i][d]||fix[j][d])return;if(G[i][d]!=G[j][d])dif=true;} if(!dif)return;
  const x=G[i],y=G[j],sw=()=>{for(let d=a;d<b;d++){const t=x[d];x[d]=y[d];y[d]=t;}}; sw(); const ci=rowCost(D,i,x,avg),cj=rowCost(D,j,y,avg),dl=ci+cj-C[i]-C[j];
  if(dl<=0||rnd()<Math.exp(-dl/T)){C[i]=ci;C[j]=cj;cost+=dl;if(cost<bc-1e-6){bc=cost;best=G.map(r=>r.slice());}}else sw(); }
 // 決まりを守れない所は、人に無理をさせず休みにして「足りない」と出す。その後、無理なく入れる人がいれば入れる
 function finish(){ const g=(best||G).map(r=>r.slice()),X=D.rule.max,w=v=>v>0&&v<=D.N;
  for(let p=0;p<N;p++){const r=g[p],P=D.people[p];for(let t=0;t<M&&hard(D,p,r);t++){let run=P.run,last=P.last,hit=-1;for(let d=0;d<M&&hit<0;d++){const v=r[d];if(w(v))run++;else run=0;if(w(v)&&(run>X||D.A[last]||P.no[v])){for(let e=d;e>=0&&d-e<=X;e--)if(!fix[p][e]&&w(r[e])&&(e==d||run>X||e==d-1)){hit=e;break;}if(hit<0)break;}last=v;}if(hit<0)break;r[hit]=R;}
   while(offs(D,p,r)<D.rule.off){let hit=-1,sc=-1;for(let d=0;d<M;d++)if(!fix[p][d]&&w(r[d])&&!D.A[d?r[d-1]:P.last]){let a=0,b=0;while(d-a-1>=0&&w(r[d-a-1]))a++;while(d+b+1<M&&w(r[d+b+1]))b++;const x=(D.want[p][d]==R?100:0)+Math.min(a,b)+(g.filter(q=>q[d]==r[d]).length>D.need[d][r[d]]?200:0);if(x>sc){sc=x;hit=d;}}if(hit<0)break;r[hit]=R;}}
  for(let d=0;d<M;d++)for(const k of order){let n=D.need[d][k]-g.filter(r=>r[d]==k).length;const who=[...g.keys()].filter(p=>!fix[p][d]&&g[p][d]==R&&D.want[p][d]!=R).sort((a,b)=>offs(D,b,g[b])-offs(D,a,g[a]));
   for(const p of who){if(n<=0)break;const h=hard(D,p,g[p]);g[p][d]=k;if(hard(D,p,g[p])>h||offs(D,p,g[p])<D.rule.off)g[p][d]=R;else n--;}}
  return g; }
 return {start,step,finish,get best(){return best||G;}}; }
// 気をつける所。lv 2 は決まり、1 は希望など
function check(D,G){ const L=[],add=(lv,p,d,t)=>L.push({lv,p,d,t}),K=['',...D.K.map(k=>k.n),D.rest],R=D.rule,dn=d=>D.days[d].n+'日';
 for(let d=0;d<D.days.length;d++){if(G.some(r=>!r[d]))continue;for(let k=1;k<=D.N;k++){const n=D.need[d][k]-G.filter(r=>r[d]==k).length;if(n>0)add(2,-1,d,`${dn(d)}（${D.days[d].w}） ${K[k]}が${n}人足りない`);}}
 G.forEach((r,p)=>{const P=D.people[p];let run=P.run,last=P.last;r.forEach((v,d)=>{const w=v>0&&v<=D.N;if(w)run++;else run=0;if(w&&(run==R.max+1||(run>R.max&&d==0)))add(2,p,d,`${P.n} ${dn(d)}で${run}連勤`);else if(w&&run>R.max)add(2,p,d,'');
   if(w&&D.A[last])add(2,p,d,`${P.n} ${dn(d)} ${K[last]}の次の日に${K[v]}`);else if(w&&last<=D.N&&last>v)add(1,p,d,`${P.n} ${dn(d)} ${K[last]}の次の日に${K[v]}`);if(w&&P.no[v])add(2,p,d,`${P.n} ${dn(d)} ${K[v]}はできない人`);const q=D.want[p][d];if(q&&v&&v!=9&&q!=v)add(1,p,d,`${P.n} ${dn(d)} 希望は${K[q]}`);last=v;});
  if(!r.includes(0)){const o=offs(D,p,r);if(o<R.off)add(2,p,-1,`${P.n} 休みが${o}日（決まりは${R.off}日）`);}});
 return L.sort((a,b)=>b.lv-a.lv); }
// 決まりを式にして HiGHS に渡し、一番良い答えを求める。x{人}_{日}_{勤務} が 1 なら、その日その勤務
function shiftModel(D,G0,keep){ const M=D.days.length,R=D.rule,KS=D.K.map((_,i)=>i+1),AS=KS.filter(k=>D.A[k]),obj=[],st=[],bin=[],v=(p,d,k)=>`x${p}_${d}_${k}`,sum=a=>a.join(' + '),work=(p,d)=>sum(KS.map(k=>v(p,d,k)));let c=0;const S=(a,op,b)=>st.push(` c${c++}: ${a} ${op} ${b}`);
 for(let d=0;d<M;d++)for(const k of KS){const q=`${d}_${k}`;S(sum(D.people.map((_,p)=>v(p,d,k)))+` + s${q} + t${q} + u${q} - o${q}`,'=',D.need[d][k]);S('s'+q,'<=',1);S('t'+q,'<=',1);obj.push('1000 s'+q,'1200 t'+q,'1600 u'+q,'300 o'+q);}
 D.people.forEach((P,p)=>{ for(let d=0;d<M;d++){for(const k of KS)bin.push(v(p,d,k));S(work(p,d),'<=',1);const g=kept(D,G0,keep,p,d)?G0[p][d]:0;
   for(const k of KS)if(g)S(v(p,d,k),'=',g==k?1:0);else if(P.no[k])S(v(p,d,k),'=',0);
   if(d+1<M){if(AS.length)S(sum(AS.map(k=>v(p,d,k)))+' + '+work(p,d+1),'<=',1);let z=false;for(let q=1;q<D.N;q++){const hi=KS.filter(k=>k>q&&!D.A[k]);if(hi.length){z=true;S(sum([...hi.map(k=>v(p,d,k)),...KS.filter(k=>k<=q).map(k=>v(p,d+1,k))])+` - z${p}_${d}`,'<=',1);}}if(z)obj.push(`8 z${p}_${d}`);}
   const w=g==9?0:D.want[p][d];if(w>D.N)for(const k of KS)obj.push('60 '+v(p,d,k));else if(w)obj.push('-60 '+v(p,d,w));}
  const span=(a,b)=>sum(Array.from({length:b-a},(_,i)=>work(p,a+i)));
  if(D.A[P.last])S(work(p,0),'<=',0);else if(P.last<=D.N)for(const k of KS)if(k<P.last)obj.push('8 '+v(p,0,k)); if(P.run){const n=Math.max(1,R.max+1-P.run);if(n<=M)S(span(0,n),'<=',n-1);}
  for(let d=0;d+R.max<M;d++)S(span(d,d+R.max+1),'<=',R.max);
  let all=span(0,M),pre=0;if(D.ake){pre=D.A[P.last]?1:0;for(let d=0;d+1<M;d++)for(const k of AS)all+=' + '+v(p,d,k)+'';}
  const m=new Map();for(const t of all.split(' + '))m.set(t,(m.get(t)||0)+1);const tot=[...m].map(([t,n])=>n>1?n+' '+t:t).join(' + ');
  S(tot,'<=',M-pre-R.off);S(tot+' - wx','<=',-pre);S(tot+' - wn','>=',-pre);
  if(P.nt){const n=sum(D.days.flatMap((_,d)=>AS.map(k=>v(p,d,k))));S(n+' - nx','<=',0);S(n+' - nn','>=',0);} });
 obj.push('5 wx - 5 wn');if(D.people.some(p=>p.nt))obj.push('10 nx - 10 nn'); return 'Minimize\n obj: '+obj.join('\n + ').replace(/\+ -/g,'- ')+'\nSubject To\n'+st.join('\n')+'\nBinary\n '+bin.join('\n ')+'\nEnd\n'; }
const shiftRead=(D,C,G0)=>D.people.map((_,p)=>D.days.map((_,d)=>{if(G0[p][d]==9)return 9;for(let k=1;k<=D.N;k++)if(C[`x${p}_${d}_${k}`].Primal>.5)return k;return D.R;}));
// 2 つの組み方を同じ物差しで比べる（小さいほど良い）。足りない人数は 1 日に固めず、なるべくならす
function shiftScore(D,G){ let c=0;D.need.forEach((n,d)=>{for(let k=1;k<=D.N;k++){const x=n[k]-G.filter(r=>r[d]==k).length;c+=x>0?[0,1000,2200][x]||2200+1600*(x-2):-300*x;}});
 const ns=[],ws=[],gap=a=>Math.max(...a)-Math.min(...a);G.forEach((r,p)=>{const P=D.people[p];let last=P.last,n=0;r.forEach((v,d)=>{if(v>0&&v<=D.N){if(D.A[v])n++;if(last<=D.N&&!D.A[last]&&last>v)c+=8;}if(D.want[p][d]&&v!=9&&D.want[p][d]!=v)c+=60;last=v;});ws.push(offs(D,p,r));if(P.nt)ns.push(n);});return c+5*gap(ws)+(ns.length?10*gap(ns):0); }
if(typeof module!='undefined')module.exports={prep,kept,offs,makeSolver,check,shiftModel,shiftRead,shiftScore};
