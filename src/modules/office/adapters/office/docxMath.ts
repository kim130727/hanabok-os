export const templates={
  integral:["적분","∫","docx.631"],sum:["합계","∑","docx.632"],product:["곱","∏","docx.633"],
  limit:["극한","lim","docx.634"],log:["로그","log","docx.635"],trig:["삼각함수","sin","docx.636"],
  delimiter:["괄호","(x)","docx.637"],accent:["악센트","x̂","docx.638"],
  system:["연립 수식","{ ⋮","docx.639"],array:["수식 배열","≡","docx.640"],
  scripts:["상하 첨자","xᵢⁿ","docx.641"],prescripts:["좌측 첨자","₆¹²C","docx.642"],
  fraction:["분수","⅔","docx.645"],radical:["근호","√x","docx.646"],text:["텍스트","Aa","docx.647"],
} as const;
export type Kind=keyof typeof templates;
export const kinds=Object.keys(templates) as Kind[];
export const functions=["sin","cos","tan","cot","sec","csc","sinh","cosh","tanh"];
export const pairs=["()","[]","{}","⟨⟩","||","‖‖"];
export const accents=["\u0302","\u0303","\u0305","\u0307","\u0308","\u20d7"];
export const marks=["ˆ","˜","¯","˙","¨","→"];
export type Formula={kind:Kind;body:string;lower:string;upper:string;symbol:string;rows:string[];align:boolean;
  noBar:boolean;hideDegree:boolean;style:"normal"|"p"|"i";grow:boolean;fence:string};
export function sample(kind:Kind):Formula {
  const body={integral:"f(x) dx",sum:"i",product:"aᵢ",limit:"f(x)",log:"x",trig:"θ",delimiter:"a + b",accent:"x",system:"",array:"",
    scripts:"x",prescripts:"C",fraction:"a + b",radical:"x",text:"속도"}[kind];
  const lower={integral:"0",sum:"i=1",product:"i=1",limit:"x→0",log:"2",trig:"",delimiter:"",accent:"",system:"",array:"",
    scripts:"i",prescripts:"6",fraction:"c",radical:"3",text:""}[kind];
  const symbol=kind==="trig"?functions[0]:kind==="accent"?accents[0]:kind==="delimiter"?pairs[0]:"";
  return {kind,body,lower,upper:kind==="integral"?"1":kind==="prescripts"?"12":"n",symbol,align:true,
    noBar:false,hideDegree:true,style:"normal",grow:false,fence:"",
    rows:kind==="system"?["x + y = 3","x − y = 1"]:["a = b + c","a − c = b"]};
}
export function splitRow(row:string,align:boolean) {
  if (!align) return [row];
  const i=row.search(/[=<>≤≥≈≠≡]/u);
  if (i<1||!row.slice(0,i).trim()||!row.slice(i+1).trim())
    throw Error("줄맞춤을 사용하려면 각 줄의 관계 기호 양쪽에 식을 입력하세요.");
  return [row.slice(0,i),row.slice(i)];
}
export function validate(f:Formula) {
  if (!kinds.includes(f.kind)) throw Error("수식 종류를 선택하세요.");
  const multi=f.kind==="array"||f.kind==="system";
  const values=multi?f.rows:[f.body,f.lower,f.upper];
  if (values.some(s=>s.length>500||/[\p{Cc}\p{Cs}\uFFFE\uFFFF]/u.test(s)))
    throw Error("항목마다 줄 바꿈과 제어 문자 없이 500자 이내로 입력하세요.");
  if (multi) {
    if (f.rows.length<2||f.rows.length>12||f.rows.some(r=>!r.trim())) throw Error("빈 줄 없이 2~12개의 식을 입력하세요.");
    f.rows.forEach(row=>splitRow(row,f.align));
  } else if (!f.body.trim()) throw Error("수식 내용을 입력하세요.");
  else if (f.kind==="limit"&&!f.lower.trim()) throw Error("극한 조건을 입력하세요.");
  if ((f.kind==="scripts"||f.kind==="prescripts")&&(!f.lower.trim()||!f.upper.trim()))
    throw Error("아래 첨자와 위 첨자를 모두 입력하세요.");
  if (f.kind==="fraction") {
    if (!f.lower.trim()) throw Error("분모를 입력하세요.");
    if (f.fence&&!pairs.includes(f.fence)) throw Error("분수의 괄호 쌍을 선택하세요.");
  }
  if (f.kind==="radical"&&!f.hideDegree&&!f.lower.trim()) throw Error("근호 차수를 입력하세요.");
  if (f.kind==="text"&&!["normal","p","i"].includes(f.style)) throw Error("텍스트 스타일을 선택하세요.");
  const choices=f.kind==="trig"?functions:f.kind==="delimiter"?pairs:f.kind==="accent"?accents:null;
  if (choices&&!choices.includes(f.symbol)) throw Error("기호를 선택하세요.");
}

export type Part={name:string;value?:string;txt?:string;items:Part[]};
const node=(name:string,...items:Part[]):Part=>({name,items});
const prop=(name:string,value:string):Part=>({name,value,items:[]});
function run(txt:string,style?:Formula["style"]|"align") {
  const pr=style?[node("rPr",style==="align"?node("aln"):style==="normal"?node("nor"):prop("sty",style))]:[];
  return node("r",...pr,{...node("t"),txt});
}
const arg=(name:string,s:string)=>node(name,...(s.trim()?[run(s)]:[]));
const delimit=(begin:string,end:string,expression:Part,grow=false)=>
  node("d",node("dPr",prop("begChr",begin),prop("endChr",end),
    ...(grow?[prop("grow","1"),prop("shp","match")]:[])),node("e",expression));

export function build(f:Formula):Part {
  validate(f);
  const math=(part:Part)=>node("oMath",part);
  const {kind,body,symbol,lower,upper}=f;
  if (kind==="integral"||kind==="sum"||kind==="product") {
    const props=[prop("chr",templates[kind][1]),prop("limLoc",kind==="integral"?"subSup":"undOvr")];
    if (!lower.trim()) props.push(prop("subHide","1"));
    if (!upper.trim()) props.push(prop("supHide","1"));
    return math(node("nary",node("naryPr",...props),arg("sub",lower),arg("sup",upper),arg("e",body)));
  }
  if (kind==="limit"||kind==="log"||kind==="trig") {
    const name=run(kind==="trig"?symbol:templates[kind][1],"p");
    const fn=kind==="limit"?node("limLow",node("e",name),arg("lim",lower)):
      kind==="log"&&lower.trim()?node("sSub",node("e",name),arg("sub",lower)):name;
    return math(node("func",node("fName",fn),arg("e",body)));
  }
  if (kind==="delimiter") return math(delimit(symbol[0],symbol[1],run(body),f.grow));
  if (kind==="scripts") return math(node("sSubSup",arg("e",body),arg("sub",lower),arg("sup",upper)));
  if (kind==="prescripts") return math(node("sPre",arg("sub",lower),arg("sup",upper),arg("e",body)));
  if (kind==="fraction") {
    const frac=node("f",node("fPr",prop("type",f.noBar?"noBar":"bar")),arg("num",body),arg("den",lower));
    return math(f.fence?delimit(f.fence[0],f.fence[1],frac,true):frac);
  }
  if (kind==="radical") return math(node("rad",node("radPr",prop("degHide",f.hideDegree?"1":"0")),
    arg("deg",f.hideDegree?"":lower),arg("e",body)));
  if (kind==="text") return math(run(body,f.style));
  if (kind==="accent") return math(node("acc",node("accPr",prop("chr",symbol)),arg("e",body)));
  const array=node("eqArr",...f.rows.map(row=>{
    const [left,right]=splitRow(row,f.align);
    return node("e",run(left),...(right?[run(right,"align")]:[]));
  }));
  return math(kind==="system"?delimit("{","",array):array);
}

const sub=(p:Part|undefined,key:string)=>p?.items.find(n=>n.name===key);
const literal=(p?:Part):string=>p?.txt??p?.items.map(literal).join("")??"";
function same(a:Part,b:Part):boolean {
  return a.name===b.name&&a.value===b.value&&a.txt===b.txt&&a.items.length===b.items.length&&
    a.items.every((item,i)=>same(item,b.items[i]));
}
// Only edit structures that can be encoded again without dropping any nodes.
export function read(root:Part):Formula|undefined {
  const p=root.items[0];
  if (!p) return;
  let f:Formula;
  const array=p.name==="d"?sub(sub(p,"e"),"eqArr"):sub(root,"eqArr");
  const frac=p.name==="d"?sub(sub(p,"e"),"f"):sub(root,"f");
  const pr=sub(p,"dPr");
  const pair=(sub(pr,"begChr")?.value??"")+(sub(pr,"endChr")?.value??"");
  if (frac) {
    f=sample("fraction");
    f.body=literal(sub(frac,"num"));f.lower=literal(sub(frac,"den"));
    f.noBar=sub(sub(frac,"fPr"),"type")?.value==="noBar";
    f.fence=pair;
  } else if (p.name==="sSubSup"||p.name==="sPre") {
    f=sample(p.name==="sPre"?"prescripts":"scripts");
    f.lower=literal(sub(p,"sub"));f.upper=literal(sub(p,"sup"));
  } else if (p.name==="rad") {
    f=sample("radical");
    f.hideDegree=sub(sub(p,"radPr"),"degHide")?.value==="1";
    f.lower=literal(sub(p,"deg"));
  } else if (p.name==="r") {
    f=sample("text");f.body=literal(p);
    const style=sub(sub(p,"rPr"),"sty")?.value;
    f.style=style==="p"||style==="i"?style:"normal";
  } else if (array) {
    f=sample(p.name==="d"?"system":"array");
    f.rows=array.items.map(literal);
    f.align=array.items.some(row=>row.items.some(r=>sub(sub(r,"rPr"),"aln")));
  } else if (p.name==="nary") {
    const op=sub(sub(p,"naryPr"),"chr")?.value;
    f=sample(op==="∫"?"integral":op==="∑"?"sum":"product");
    f.lower=literal(sub(p,"sub"));f.upper=literal(sub(p,"sup"));
  } else if (p.name==="func") {
    const fn=sub(p,"fName")?.items[0];
    if (fn?.name==="limLow") {f=sample("limit");f.lower=literal(sub(fn,"lim"));}
    else if (fn?.name==="sSub"||literal(fn)==="log") {f=sample("log");f.lower=literal(sub(fn,"sub"));}
    else {f=sample("trig");f.symbol=literal(fn);}
  } else if (p.name==="acc") {
    f=sample("accent");f.symbol=sub(sub(p,"accPr"),"chr")?.value??"";
  } else if (p.name==="d") {
    f=sample("delimiter");f.symbol=pair;f.grow=sub(pr,"grow")?.value==="1";
  } else return;
  if (!array&&!frac&&p.name!=="r") f.body=literal(sub(p,"e"));
  try {return same(root,build(f))?f:undefined;} catch {return;}
}
