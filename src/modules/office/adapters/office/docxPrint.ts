export type PrintOptions={
  scope:"all"|"current"|"range"|"selection";range:string;first:number;last:number;
  parity:"all"|"odd"|"even";reverse:boolean;twoUp:boolean;
  comments:boolean;hidden:boolean;background:boolean;
};
export function printDefaults(index:number):PrintOptions {
  return {scope:"all",range:"",first:index,last:index,parity:"all",reverse:false,twoUp:false,
    comments:false,hidden:false,background:true};
}

// Page numbers stay one-based. Filter original numbers before reversing or pairing.
export function printOrder(o:PrintOptions,total:number,current:number) {
  if (!Number.isSafeInteger(total)||total<1) throw Error("인쇄할 쪽을 확인할 수 없습니다.");
  const pages=new Set<number>();
  if (o.scope==="current") {
    if (!Number.isInteger(current)||current<1||current>total) throw Error("현재 쪽을 다시 확인하세요.");
    pages.add(current);
  } else if (o.scope==="range") {
    let work=0;
    for (const token of o.range.split(",")) {
      const match=/^(\d+)(?:\s*-\s*(\d+))?$/.exec(token.trim());
      const start=Number(match?.[1]),end=Number(match?.[2]??start);
      if (!match||start<1||start>end||end>total)
        throw Error("1~"+total+"쪽 사이에서 1, 3-5처럼 범위를 입력하세요.");
      work+=end-start+1;
      if (work>total*10+100) throw Error("중복 범위를 줄여 주세요.");
      for (let p=start;p<=end;p++) pages.add(p);
    }
  } else {
    for (let p=1;p<=total;p++) pages.add(p);
  }
  const order=[...pages].filter(n=>o.parity==="all"||n%2===(o.parity==="odd"?1:0));
  if (!order.length) throw Error("선택한 범위에 출력할 쪽이 없습니다.");
  return o.reverse?order.reverse():order;
}

export function paragraphRange(o:PrintOptions,count:number) {
  if (![o.first,o.last].every(Number.isInteger)||o.first<0||o.first>o.last||o.last>=count)
    throw Error("시작 문단과 끝 문단을 순서대로 선택하세요.");
  return [o.first,o.last];
}

// Two portrait or landscape pages share a landscape A4 sheet without stretching.
export function printBox(w:number,h:number,index:number,twoUp:boolean) {
  if (!Number.isFinite(w+h)||w<=0||h<=0) throw Error("인쇄 용지 크기를 확인하세요.");
  if (!twoUp) return {paper:[w,h] as [number,number],box:{x:0,y:0,width:w,height:h}};
  const paper:[number,number]=[841.89,595.28];
  const half=paper[0]/2,scale=Math.min((half-24)/w,(paper[1]-24)/h);
  const width=w*scale,height=h*scale;
  return {paper,box:{x:(index%2)*half+(half-width)/2,y:(paper[1]-height)/2,width,height}};
}
