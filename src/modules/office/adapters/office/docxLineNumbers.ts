export const restarts={continuous:"연속",newPage:"페이지마다",newSection:"구역마다"};
export type LineRule={restart:string;start:string;every:string;distance:string};
export const defaultRule:LineRule={restart:"continuous",start:"1",every:"1",distance:""};
export type Line={page:number;section:number;paragraph:number;text:string;x:number;y:number;rtl:boolean};
export type NumberedLine=Line & {label:string;gap:number};

export function encodeRule(rule:LineRule) {
  if (!Object.hasOwn(restarts,rule.restart)) throw Error("번호 재시작 방식을 선택하세요.");
  if (!/^\d+$/.test(rule.start) || Number(rule.start)<1 || Number(rule.start)>32768)
    throw Error("시작 번호는 1~32768 사이 정수로 입력하세요.");
  if (!/^\d+$/.test(rule.every) || Number(rule.every)<1 || Number(rule.every)>100)
    throw Error("번호 간격은 1~100 사이 정수로 입력하세요.");
  const twips=Number(rule.distance)*20;
  if (rule.distance!=="" && (!rule.distance.trim() || !Number.isFinite(twips) ||
      twips<0 || twips>31680 || Math.abs(twips-Math.round(twips))>1e-7))
    throw Error("본문과의 거리는 0~1584pt에서 0.05pt 단위로 입력하세요.");
  // Word stores the number of skipped lines, not the first displayed value.
  return {restart:rule.restart,start:String(Number(rule.start)-1),countBy:String(Number(rule.every)),
    distance:rule.distance===""?"":String(Math.round(twips))};
}

export function numberedLines(lines:Line[],rules:(LineRule|null)[],hidden:Set<number>):NumberedLine[] {
  let next=1,page=-1,section=-1,active=false;
  const output:NumberedLine[]=[];
  for (const line of lines) {
    const rule=rules[line.section];
    if (rule && (!active || rule.restart==="newSection" && section!==line.section ||
        rule.restart==="newPage" && page!==line.page)) next=Number(rule.start);
    page=line.page;
    section=line.section;
    active=!!rule;
    // Represent a table once in the counter, without numbering its cells.
    if (line.paragraph<0) {if (rule) next++;continue;}
    const count=rule && !hidden.has(line.paragraph);
    const label=count && next%Number(rule.every)===0?String(next):"";
    output.push({...line,label,gap:rule?.distance?Number(rule.distance):9});
    if (count) next++;
  }
  return output;
}

export function sameRule(a:LineRule|null,b:LineRule|null) {
  if (!a || !b) return a===b;
  return a.restart===b.restart && a.start===b.start && a.every===b.every && a.distance===b.distance;
}
