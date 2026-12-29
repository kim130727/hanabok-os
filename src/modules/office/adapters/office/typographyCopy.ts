import {W,type selectedRuns} from "./docxRunCopy";
import {metrics,metricKeys,languageKeys,emptyFields,encodeMetric,languageTag,convertWidth,type Typography} from "./docxTypography";

export function typographySource(source:ReturnType<typeof selectedRuns>,property:(props:Element,key:string)=>Element) {
  const current={...emptyFields};
  function common(node:string,attribute="val",factor=1) {
    const values=new Set(source.spans.map(({run})=>{
      const value=run.getElementsByTagNameNS(W,node)[0]?.getAttributeNS(W,attribute);
      if (!value) return "";
      return node==="lang"?value:String(Number(value)/factor);
    }));
    return values.size===1?[...values][0]:"혼합";
  }
  for(const key of metricKeys) current[key]=common(key,"val",metrics[key].factor);
  for(const key of languageKeys) current[key]=common("lang",key);
  const size=Number(common("sz","val",2));
  return {current,points:size>0 && size<=400?size:12,
    createCopy({fields,width,clear}:Typography) {
      // Validate all entries before splitting the first run. A retry must not
      // see half-applied changes if a language tag or numeric value is invalid.
      const numbers=metricKeys.filter(key=>fields[key]!=="").map(key=>[key,encodeMetric(key,fields[key])]);
      const tags=languageKeys.filter(key=>fields[key].trim()).map(key=>[key,languageTag(fields[key])]);
      return source.createCopy((props,text)=>{
        if (clear) {
          for(const node of Array.from(props.children)) {
            if (node.namespaceURI===W && [...metricKeys,"lang"].includes(node.localName)) node.remove();
          }
        }
        for (const [key,value] of numbers)
          property(props,key).setAttributeNS(W,"w:val",value);
        for (const [key,value] of tags)
          property(props,"lang").setAttributeNS(W,"w:"+key,value);
        if (width!=="keep") text.textContent=convertWidth(text.textContent??"",width);
      });
    }
  };
}
