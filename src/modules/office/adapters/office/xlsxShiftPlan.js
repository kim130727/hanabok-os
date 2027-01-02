import {originalIntersection,prepareIntersection} from "./xlsxFormulaSyntax.js";
import {rectangle,position} from "./xlsxRangeEdit.js";
import {columnName,lineBounds} from "./xlsxDimensions.js";

export const shiftLabels={
  "xlsx.841":"셀 삽입 · 오른쪽으로", "xlsx.842":"셀 삽입 · 아래로",
  "xlsx.843":"셀 삭제 · 왼쪽으로", "xlsx.844":"셀 삭제 · 위로",
  "xlsx.845":"행 복제 삽입", "xlsx.846":"열 복제 삽입",
  "xlsx.847":"행 이동", "xlsx.848":"열 이동",
  "xlsx.849":"보이는 행만 복사", "xlsx.850":"보이는 열만 복사"
};

export function shiftKind(command) {
  if (!Object.hasOwn(shiftLabels,command)) throw Error("지원하지 않는 셀 명령입니다.");
  const id=Number(command.slice(5));
  const line=id>=845, row=line?id%2===1:id%2===0;
  return {line,row,axis:row?"row":"column",move:id===847||id===848,remove:id===843||id===844,visible:id>=849};
}

// Operate on one axis at a time. All indices below are one-based.
export function shiftPlan({command,range,destination},hidden) {
  const kind=shiftKind(command);
  const {row,line,axis,move,visible,remove}=kind;
  const max=row?1048576:16384;
  let first,last,low=1,high=row?16384:1048576,target;
  if (line) {
    [first,last]=lineBounds(axis,range);
    if (last-first>=4096) throw Error("행 또는 열은 4,096개까지 선택하세요.");
  } else {
    const r=rectangle(range);
    [first,last,low,high]=(row?[r.top,r.bottom,r.left,r.right]:[r.left,r.right,r.top,r.bottom]).map(n=>n+1);
  }
  const count=last-first+1;
  const copies=new Map();
  if (move) {
    if (!destination || destination.includes(":")) throw Error("이동 후 첫 위치를 하나만 입력하세요.");
    [target]=lineBounds(axis,destination);
    if (target===first) throw Error("다른 위치를 선택하세요.");
    if (target+count-1>max) throw Error("시트 끝을 넘습니다.");
  } else if (line) {
    for (let n=first;n<=last;n++) if (!visible || !hidden?.has(n)) copies.set(n,last+copies.size+1);
    if (!copies.size) throw Error("복사할 보이는 항목이 없습니다.");
    if ((!visible || hidden) && last+copies.size>max) throw Error("시트 끝에 복사할 공간이 없습니다.");
  }
  const start=line?last+1:first, delta=line?copies.size:count;
  function map(n,other) {
    if (other<low || other>high) return n;
    if (move) {
      if (n>=first && n<=last) return target+n-first;
      if (n>=target && n<first) return n+count;
      if (n>last && n<target+count) return n-count;
      return n;
    }
    if (n<start) return n;
    if (remove) return n<=last?null:n-count;
    return n+delta;
  }
  function interval(a,b,c,d) {
    const left=Math.min(a,b),right=Math.max(a,b);
    if (Math.max(c,d)<low || Math.min(c,d)>high) return [a,b];
    if (right<(move?Math.min(first,target):start)) return [a,b];
    if (Math.min(c,d)<low || Math.max(c,d)>high)
      throw Error("수식 범위 일부만 이동할 수 없습니다.");
    const ordered=(lo,hi)=>a<=b?[lo,hi]:[hi,lo];
    if (move) {
      // The permutation is a translation on each piece. A rectangular
      // reference survives only when its image is still contiguous.
      const cuts=[left,right,first,last,target,target+count-1,first-1,last+1,target-1,target+count]
        .filter(n=>left<=n&&n<=right).map(n=>map(n,c));
      const lo=Math.min(...cuts),hi=Math.max(...cuts);
      if (hi-lo!==right-left) throw Error("이동하면 수식 범위가 분리됩니다.");
      return ordered(lo,hi);
    }
    if (remove) {
      if (left>=first && right<=last) return null;
      return ordered(left<first?left:Math.max(first,left-count),right<=last?first-1:right-count);
    }
    return [map(a,c),map(b,c)];
  }
  return {...kind,map,interval,copies,max,first,last,target};
}

const reference=/(?:"(?:[^"]|"")*")|(?<![\p{L}\p{N}_.$])((?:'(?:[^']|'')+'|[\p{L}\p{N}_.]+)!)?(\$?[A-Z]{1,3}\$?[1-9]\d{0,6})(?:\s*:\s*(\$?[A-Z]{1,3}\$?[1-9]\d{0,6}))?(?![\p{L}\p{N}_.(])/giu;
function point(ref,row) {
  const p=position(ref.toUpperCase());
  return row?[p.row+1,p.col+1]:[p.col+1,p.row+1];
}

export function rewriteRefs(text,plan,name,local,offset=0) {
  // Rebase the source operands, not the temporary intersection rectangle.
  // A mixed anchor can change which operand supplies an edge.
  const source=originalIntersection(text);
  if (source!==text) {
    const moved=rewriteRefs(source,plan,name,local,offset);
    const prepared=prepareIntersection(moved);
    if (moved===prepared) throw Error("교집합 수식의 이동 결과를 보존할 수 없습니다.");
    return prepared;
  }
  const {row,max}=plan;
  const plain=text.replace(/"(?:[^"]|"")*"/g,"");
  if (/[\[\]]|(?:\d+|[A-Z]+)\s*:\s*\$?(?:\d+|[A-Z]+)(?![\w$])|:[^!()+*/,-]+!|\bINDIRECT\s*\(/i.test(plain.replace(/\$?[A-Z]{1,3}\$?\d+\s*:\s*\$?[A-Z]{1,3}\$?\d+/gi,"")))
    throw Error("외부·구조화 참조, 간접 참조 또는 전체 행열 참조가 있습니다.");
  return text.replace(reference,(token,sheet,a,b)=>{
    if (!a) return token;
    const onSheet=sheet?sheet.slice(0,-1).replace(/^'|'$/g,"").replaceAll("''","'").toLowerCase()===name.toLowerCase():local;
    let first,second;
    try {
      first=point(a,row);
      second=b?point(b,row):first;
    } catch (error) {
      // XFE1 and A1048577, for example, can be defined names.
      if (!b) return token;
      throw error;
    }
    const [i,c]=first,[j,d]=second;
    const pair=onSheet?plan.interval(i,j,c,d):[i,j];
    if (!pair) return "#REF!";
    function format(ref,n) {
      const [,col,abs,num]=/^(\$?[A-Z]+)(\$?)(\d+)$/i.exec(ref);
      if (!(row?abs:col.startsWith("$"))) n+=offset;
      // The referenced cell may leave the grid even when all stored
      // cells fit. Preserve the rest of the formula and its error cache.
      if (n<1 || n>max) return "#REF!";
      return row?col+abs+n:(col.startsWith("$")?"$":"")+columnName(n)+abs+num;
    }
    return (sheet??"")+format(a,pair[0])+(b?":"+format(b,pair[1]):"");
  });
}
