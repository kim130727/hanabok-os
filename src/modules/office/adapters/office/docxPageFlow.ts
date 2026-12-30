// Keep editable offsets and link targets intact. These hints are only for a
// disposable layout copy. The worker still measures and breaks the text.
const join="\u2060";
const particles=/[가-힣](?:으로부터|에서부터|에게서|에서는|으로는|으로|에게|에서|까지|부터|에는|은|는|이|가|을|를|과|와|의|에|도|만|로)(?=$|[\s.,!?…。，、！？)\]”’])/gu;
const network=/https?:\/\/[^\s]+/giu;

export function flowText(value:string) {
  const korean=(s:string)=>s.replace(particles,token=>Array.from(token).join(join));
  let output="",start=0;
  for (const hit of value.matchAll(network)) {
    output+=korean(value.slice(start,hit.index));
    // Percent escapes are indivisible. Keep the URL's normal punctuation
    // break opportunities and the renderer's fallback for overlong paths.
    output+=hit[0].replace(/%[\da-f]{2}/gi,s=>s.split("").join(join));
    start=hit.index+hit[0].length;
  }
  return output+korean(value.slice(start));
}

export function inlineMinimum(cy:number,top:number,bottom:number) {
  if (![cy,top,bottom].every(n=>Number.isSafeInteger(n)&&n>=0)||!cy) return 0;
  const twips=Math.ceil((cy+top+bottom)/635);
  return twips<=31680?twips:0;
}

export type PhysicalPage={pageIndex:number;sectionIndex:number;parityFiller:boolean};
export type PageMap={pages:PhysicalPage[];paragraphs:string[];
  fragments:{pageIndex:number;blockId:string}[]};

// Count physical pages, including parity fillers, independently of PAGE labels.
// A continuous section can share its first or last page with another section.
export function physicalSections(map:PageMap,total:number,indices:number[],count:number) {
  if (total<1||map.pages.length!==total||indices.length!==map.paragraphs.length) return;
  const sections=map.pages.map(()=>new Set<number>());
  const byId=new Map(map.paragraphs.map((id,i)=>[id,indices[i]]));
  if (byId.size!==indices.length) return;
  for (const [index,p] of map.pages.entries()) {
    if (p.pageIndex!==index||!Number.isInteger(p.sectionIndex)||p.sectionIndex<0||p.sectionIndex>=count) return;
    sections[index].add(p.sectionIndex+1);
  }
  for (const {pageIndex,blockId} of map.fragments) {
    const page=map.pages[pageIndex];
    if (!page) return;
    const section=byId.get(blockId);
    if (section&&!page.parityFiller) sections[pageIndex].add(section);
  }
  return sections.map((set,page)=>({page,sections:[...set]}));
}
