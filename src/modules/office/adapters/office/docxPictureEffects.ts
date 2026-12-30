export const tones = {original:"원래 색", grayscl:"회색조", biLevel:"흑백", duotone:"두 가지 색"};
export const edges = {
  outerShdw:["외부 그림자","docx.496",6], innerShdw:["내부 그림자","docx.497",4],
  glow:["광선","docx.498",9], softEdge:["부드러운 가장자리","docx.499",5],
} as const;
export type Edge = keyof typeof edges;
export const edgeKeys = Object.keys(edges) as Edge[];
export type Effects = {
  bright:number; contrast:number;
  mode:keyof typeof tones; threshold:number; dark:string; light:string;
} & Record<Edge,number|null>;

export const plain:Effects = {
  bright:0,contrast:0,mode:"original",threshold:50,dark:"#603716",light:"#fff2d5",
  outerShdw:null,innerShdw:null,glow:null,softEdge:null,
};

export const styles:Record<string,Effects> = {
  "효과 없음":plain,
  "선명하게":{...plain,bright:6,contrast:24,outerShdw:6},
  "은빛":{...plain,mode:"grayscl",contrast:12,innerShdw:6},
  "세피아":{...plain,mode:"duotone",softEdge:6},
  "푸른 광선":{...plain,mode:"duotone",dark:"#113064",light:"#dcf7ff",glow:12},
};

export function percent(n:number) {return Math.round(n*1000);}
export function emu(n:number) {return Math.round(n*12700);}

export function validate(d:Effects) {
  for (const n of [d.bright,d.contrast])
    if (!Number.isFinite(n)||Math.abs(n)>100) throw Error("밝기와 대비는 −100~100%로 지정하세요.");
  if (!Object.hasOwn(tones,d.mode)) throw Error("지원하는 색상 모드를 선택하세요.");
  if (!Number.isFinite(d.threshold)||d.threshold<0||d.threshold>100)
    throw Error("흑백 기준은 0~100%로 지정하세요.");
  if (![d.dark,d.light].every(color=>/^#[0-9a-f]{6}$/i.test(color))) throw Error("두 색을 확인하세요.");
  for (const k of edgeKeys) {
    const n=d[k];
    if (n!==null&&(!Number.isFinite(n)||n<0||n>100)) throw Error("효과 반경은 0~100pt로 지정하세요.");
  }
}

export function toneChanged(a:Effects,b:Effects) {
  return a.mode!==b.mode ||
    (b.mode==="biLevel"&&percent(a.threshold)!==percent(b.threshold)) ||
    (b.mode==="duotone"&&(a.dark.toLowerCase()!==b.dark.toLowerCase()||a.light.toLowerCase()!==b.light.toLowerCase()));
}

export function same(a:Effects,b:Effects) {
  return !toneChanged(a,b)&&percent(a.bright)===percent(b.bright)&&percent(a.contrast)===percent(b.contrast)&&
    edgeKeys.every(k=>(a[k]===null?null:emu(a[k]))===(b[k]===null?null:emu(b[k])));
}

// Work only on the reduced preview. The embedded image is never re-encoded.
export function recolor(pixels:Uint8ClampedArray,d:Effects) {
  const rgb=(hex:string)=>[1,3,5].map(i=>parseInt(hex.slice(i,i+2),16));
  const dark=rgb(d.dark),light=rgb(d.light);
  const slope=d.contrast>0?100/Math.max(0.001,100-d.contrast):1+d.contrast/100;
  const bias=255*d.bright/100;
  for (let i=0;i<pixels.length;i+=4) {
    for (let c=0;c<3;c++) pixels[i+c]=(pixels[i+c]-127.5)*slope+127.5+bias;
    if (d.mode==="original") continue;
    const f=(0.299*pixels[i]+0.587*pixels[i+1]+0.114*pixels[i+2])/255;
    for (let c=0;c<3;c++) {
      pixels[i+c]=d.mode==="duotone"?dark[c]+(light[c]-dark[c])*f:
        d.mode==="biLevel"?(f*100>=d.threshold?255:0):f*255;
    }
  }
}
