export const edges=["l","r","t","b"] as const;
export type Crop=Record<typeof edges[number],string>;
export type Format={flipH:boolean;flipV:boolean;crop:Crop};
export const reset:Format={flipH:false,flipV:false,crop:{l:"0",r:"0",t:"0",b:"0"}};

export function cropUnits(crop:Crop) {
  const values=edges.map(key=>{
    const pt=crop[key];
    if (!/^(?:\d+(?:\.\d{0,3})?|\.\d{1,3})$/.test(pt)||Number(pt)>100)
      throw Error("자르기 비율은 0~100% 사이에서 소수점 세 자리까지 입력하세요.");
    return Math.round(Number(pt)*1000);
  });
  const [l,r,t,b]=values;
  if (l+r>=100000||t+b>=100000) throw Error("좌우 또는 상하의 합은 100%보다 작아야 합니다.");
  return {l,r,t,b};
}

export function differs(before:Format,d:Format) {
  const next=cropUnits(d.crop);
  return d.flipH!==before.flipH||d.flipV!==before.flipV||
    edges.some(k=>next[k]/1000!==Number(before.crop[k]));
}

export const mime={png:"image/png",jpeg:"image/jpeg",gif:"image/gif",svg:"image/svg+xml",emf:"image/x-emf"};
export type Kind=keyof typeof mime;
export const maxBytes=8*1024*1024;
export function identify(bytes:Uint8Array):Kind {
  if (!bytes.length||bytes.length>maxBytes) throw Error("그림은 8MB 이하 파일을 선택하세요.");
  const has=(start:number,...seq:number[])=>seq.every((n,i)=>bytes[start+i]===n);
  if (has(0,137,80,78,71,13,10,26,10)) return "png";
  if (has(0,255,216,255)) return "jpeg";
  if (has(0,71,73,70,56)&&[55,57].includes(bytes[4])&&bytes[5]===97) return "gif";
  if (bytes.length>=88&&has(0,1,0,0,0)&&has(40,32,69,77,70)&&
      new DataView(bytes.buffer,bytes.byteOffset).getUint32(48,true)===bytes.length) return "emf";
  if (/^\s*</.test(new TextDecoder().decode(bytes.subarray(0,256)))) return "svg";
  throw Error("PNG, JPEG, GIF, SVG 또는 EMF 그림을 선택하세요.");
}
