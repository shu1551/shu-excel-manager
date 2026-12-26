// 裏で動く計算役。HiGHS（highs.js と highs.wasm）で、決まりの式を解いて返す
importScripts('highs.js','shift_model.js');
const ready=Module({locateFile:f=>f});
onmessage=async e=>{const {D,G,keep}=e.data,t=Date.now();try{const H=await ready,R=H.solve(shiftModel(D,G,keep),{output_flag:false,time_limit:20});
 if(/nfeasible/.test(R.Status)){postMessage({none:true,status:R.Status});return;}let g=null;try{g=shiftRead(D,R.Columns,G);}catch(_){}
 postMessage({g,best:R.Status=='Optimal',status:R.Status,obj:R.ObjectiveValue,ms:Date.now()-t});}catch(x){postMessage({err:String(x&&x.message||x).slice(0,200)});}};
