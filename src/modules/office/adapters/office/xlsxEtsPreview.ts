import type {readEtsInputs} from "./xlsxIntegerFunctions";

type Series=Awaited<ReturnType<typeof readEtsInputs>>;
const mean=(xs:number[])=>xs.reduce((a,b)=>a+b,0)/xs.length;

function regularize({times,values,fill,aggregate}:Series) {
  if (![0,1].includes(fill)||!Number.isInteger(aggregate)||aggregate<1||aggregate>7)
    throw Error("보완은 0 또는 1, 집계는 1~7로 입력하세요.");
  const groups=new Map<number,number[]>();
  times.forEach((t,i)=>{
    const row=groups.get(t)??[];
    row.push(values[i]);
    groups.set(t,row);
  });
  const keys=[...groups.keys()].sort((a,b)=>a-b);
  if (keys.length<3) throw Error("서로 다른 관측 시점이 3개 이상 필요합니다.");
  const step=Math.min(...keys.slice(1).map((t,i)=>t-keys[i]));
  const y:number[]=[];
  for (const t of keys) {
    const row=groups.get(t)!.sort((a,b)=>a-b),n=row.length;
    const value=[mean(row),n,n,row[n-1],(row[(n-1)>>1]+row[n>>1])/2,row[0],row.reduce((a,b)=>a+b,0)][aggregate-1];
    const pos=(t-keys[0])/step,index=Math.round(pos);
    if (!Number.isFinite(pos)||Math.abs(pos-index)>1e-6||index>=keys.length/0.7)
      throw Error("일정한 간격의 시간축과 누락률 30% 이하인 자료를 사용하세요.");
    const missing=index-y.length,last=y[y.length-1];
    for (let j=1;j<=missing;j++) y.push(fill?last+(value-last)*j/(missing+1):0);
    y.push(value);
  }
  return {y,step,end:keys[keys.length-1]};
}

// Prefer the shortest lag that explains the variation in first differences.
// This is a preview heuristic, independent of Excel's seasonality selection.
function detect(y:number[]) {
  const d=y.slice(1).map((v,i)=>v-y[i]),avg=mean(d);
  const variance=mean(d.map(v=>(v-avg)**2));
  if (!variance) return 0;
  for (let lag=2;lag*2<=y.length;lag++) {
    const loss=mean(d.slice(lag).map((v,i)=>(v-d[i])**2));
    if (loss<0.2*variance) return lag;
  }
  return 0;
}

// Additive error, trend and season. Estimate initial states from the first
// two cycles and minimize one-step squared errors on a bounded parameter grid.
function fit(y:number[],period:number) {
  const m=period||1;
  const first=mean(y.slice(0,m));
  const slope=(mean(y.slice(m,2*m))-first)/m;
  const level=first-slope*(m+1)/2;
  const initial=y.slice(0,m).map((v,i)=>v-level-(i+1)*slope);
  function run(alpha:number,beta:number,gamma:number) {
    const seasonal=initial.slice();
    let l=level,b=slope,sse=0,absolute=0,symmetric=0;
    for (const [i,v] of y.entries()) {
      const predicted=l+b+seasonal[i%m],error=v-predicted;
      const scale=Math.abs(v)+Math.abs(predicted);
      sse+=error**2;
      absolute+=Math.abs(error);
      if (scale) symmetric+=2*Math.abs(error)/scale;
      l+=b+alpha*error;
      b+=beta*error;
      seasonal[i%m]+=gamma*error;
    }
    return {alpha,beta,gamma,l,b,seasonal,sse,mae:absolute/y.length,smape:symmetric/y.length,rmse:Math.sqrt(sse/y.length)};
  }
  let best=run(0.5,0.05,period?0.1:0);
  for (const a of [0.05,0.25,0.5,0.75,0.95]) for (const b of [0,0.05,0.25,0.5])
    for (const g of period?[0,0.1,0.5]:[0]) {
      const candidate=run(a,a*b,(1-a)*g);
      if (candidate.sse<best.sse) best=candidate;
    }
  return best;
}

// Invert the standard normal CDF for a two-sided interval by bisection.
function critical(level:number) {
  if (!(level>0&&level<1)) throw Error("신뢰수준은 0보다 크고 1보다 작아야 합니다.");
  let lo=0,hi=9;
  for (let i=0;i<42;i++) {
    const z=(lo+hi)/2,t=1/(1+0.2316419*z);
    const tail=Math.exp(-z*z/2)/Math.sqrt(2*Math.PI)*t*
      (0.31938153+t*(-0.356563782+t*(1.781477937+t*(-1.821255978+t*1.330274429))));
    if (2*tail>1-level) lo=z;
    else hi=z;
  }
  return (lo+hi)/2;
}

export function estimateEts(input:Series) {
  const {y,step,end}=regularize(input);
  const {stat,target,confidence}=input;
  const period=input.period===1?detect(y):input.period;
  if (!Number.isInteger(period)||period<0||period*2>y.length)
    throw Error("주기를 확인하세요. 미리보기에는 두 주기 이상이 필요합니다.");
  if (target===undefined&&stat===undefined) return period;
  const {alpha,beta,gamma,l,b,seasonal,mae,smape,rmse}=fit(y,period);
  const m=seasonal.length;
  if (stat!==undefined) {
    if (!Number.isInteger(stat)||stat<1||stat>8) throw Error("통계 번호는 1~8입니다.");
    const naive=mean(y.slice(m).map((v,i)=>Math.abs(v-y[i])));
    return [alpha,beta,gamma,naive?mae/naive:0,smape,mae,rmse,step][stat-1];
  }
  const h=(target!-end)/step;
  if (!Number.isInteger(h)||h<1||h>10000) throw Error("시간축 간격에 맞는 미래 시점을 입력하세요.");
  if (confidence===undefined) return l+h*b+seasonal[(y.length+h-1)%m];
  let variance=1;
  for (let k=1;k<h;k++) variance+=(alpha+k*beta+(k%m===0?gamma:0))**2;
  return critical(confidence)*rmse*Math.sqrt(variance);
}
