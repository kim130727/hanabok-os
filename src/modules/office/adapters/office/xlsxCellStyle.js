import {numberCode} from "./xlsxNumberFormat.js";
import {borderXml,collectDetail,detailPatch,inspectDetail,xfXml} from "./xlsxBorders.js";
import {strToU8,zipSync} from "fflate";
import {openSheet,walk,assertWritable} from "./xlsxRangeParts.js";
import {resolveRelTarget} from "./ooxmlPackage.js";
import {attributes,columnName} from "./xlsxDimensions.js";
import {position,rectangle} from "./xlsxRangeEdit.js";

const links="xl/_rels/workbook.xml.rels";
const colors=["lt1","dk1","lt2","dk2","accent1","accent2","accent3","accent4","accent5","accent6"];
const tag=(xml,n)=>xml.slice(n.start,n.tagEnd);
const escape=value=>value.replaceAll("&","&amp;").replaceAll('"',"&quot;").replaceAll("<","&lt;").replaceAll(">","&gt;");
function splice(xml,edits) {
  const result=[];
  let at=0;
  for (const [start,end,value] of edits.sort(([a,b],[c,d])=>a-c||b-d)) {
    if (start<at) throw Error("서식 변경 범위가 겹칩니다.");
    result.push(xml.slice(at,start),value);
    at=end;
  }
  return result.join("")+xml.slice(at);
}
function paths(read) {
  const sheets=new Set();
  let style,theme;
  walk(read(links),({name,attrs:a})=>{
    if (name!=="Relationship" || a.TargetMode==="External") return;
    const kind=a.Type?.split("/").at(-1);
    if (kind==="worksheet") sheets.add(resolveRelTarget(links,a.Target));
    if (kind==="styles") style=resolveRelTarget(links,a.Target);
    if (kind==="theme") theme=resolveRelTarget(links,a.Target);
  });
  if (!style) throw Error("통합 문서에 스타일 표가 없습니다.");
  return {style,theme,sheets};
}
function palette(xml) {
  const result={major:"",minor:"",colors:colors.map(()=>"")};
  if (xml) walk(xml,(n,p)=>{
    if (n.name==="latin" && ["majorFont","minorFont"].includes(p?.name))
      result[p.name.slice(0,5)]=n.attrs.typeface??"";
    const i=colors.indexOf(p?.name);
    const rgb=n.name==="srgbClr"?n.attrs.val:n.name==="sysClr"?n.attrs.lastClr:null;
    if (i>=0 && /^[0-9a-f]{6}$/i.test(rgb)) result.colors[i]="#"+rgb;
  });
  return result;
}

// Preview in HSL. The saved color remains a theme index and a signed tint.
export function shade(rgb,tint) {
  if (!/^#[0-9a-f]{6}$/i.test(rgb)) return "transparent";
  const values=rgb.slice(1).match(/../g).map(s=>parseInt(s,16)/255);
  const light=(Math.min(...values)+Math.max(...values))/2;
  const next=light+(tint<0?light:1-light)*tint;
  const scale=light>0&&light<1?Math.min(next,1-next)/Math.min(light,1-light):0;
  return "#"+values.map(v=>Math.round(255*(next+(v-light)*scale)).toString(16).padStart(2,"0")).join("");
}

function table(xml) {
  const formats=new Map(),reserved=new Set();
  const groups={fonts:[],fills:[],borders:[],cellXfs:[]},parents=new Map();
  walk(xml,(n,p)=>{
    if (p?.name==="styleSheet" && Object.hasOwn(groups,n.name)) parents.set(n.name,n);
    if (p?.name==="styleSheet" && n.name==="numFmts") {
      if (parents.has(n.name)) throw Error("중복 숫자 형식 표를 확인하세요.");
      parents.set(n.name,n);
    }
    if (n.attrs.numFmtId!==undefined) reserved.add(Number(n.attrs.numFmtId));
    if (n.name==="numFmt" && p?.name==="numFmts" && n.uri===p.uri) {
      const id=Number(n.attrs.numFmtId);
      if (!Number.isInteger(id) || id<0 || formats.has(id) || n.attrs.formatCode===undefined)
        throw Error("숫자 형식 ID와 코드를 확인하세요.");
      formats.set(id,n.attrs.formatCode);
    }
    collectDetail(n,p);
    if (p?.name==="font" || p?.name==="patternFill") (p.fields??={})[n.name]=n;
    if (n.name==="patternFill" && p?.name==="fill") p.pattern=n;
    if (p && Object.hasOwn(groups,p.name) && n.name===({fonts:"font",fills:"fill",borders:"border",cellXfs:"xf"})[p.name])
      groups[p.name].push(n);
  });
  for (const [name,items] of Object.entries(groups)) {
    const p=parents.get(name);
    if (name==="borders" && !p && !items.length) continue;
    if (!p || !items.length || (p.attrs.count!==undefined && Number(p.attrs.count)!==items.length))
      throw Error("스타일 표의 항목 수를 확인하세요. "+name);
  }
  const count=parents.get("numFmts")?.attrs.count;
  if (count!==undefined && Number(count)!==formats.size) throw Error("숫자 형식 개수를 확인하세요.");
  return {...groups,parents,formats,reserved};
}

function get(items,id=0) {
  const item=items[Number(id)];
  if (!item) throw Error("스타일 참조를 확인하세요.");
  return item;
}
function parts(sheet) {
  const pathsByType=paths(sheet.read);
  const xml=sheet.read(pathsByType.style);
  const theme=palette(pathsByType.theme?sheet.read(pathsByType.theme):"");
  return {...pathsByType,xml,theme,...table(xml)};
}
export function calendarStyles(sheet) {
  const {cellXfs,formats}=parts(sheet);
  return id=>{
    const code=Number(get(cellXfs,id).attrs.numFmtId??0);
    const custom=formats.get(code);
    if (custom) return /[yd]/i.test(custom.replace(/"[^"]*"|\[[^\]]*\]|\\./g,""));
    return (code>=14 && code<=17) || code===22 || (code>=27 && code<=31) ||
      (code>=34 && code<=36) || (code>=50 && code<=58);
  };
}

// Resolve explicit cell formats once per sort. Conditional colours and
// indexed palettes must not be mistaken for an explicit RGB match.
export function sortPalette(sheet,by,put) {
  const {style,xml,cellXfs,fonts,fills,theme}=parts(sheet);
  function color(id) {
    const xf=get(cellXfs,id).attrs;
    const pattern=get(fills,xf.fillId).pattern;
    const a=by==="fontColor"?get(fonts,xf.fontId).fields?.color?.attrs:
      pattern?.attrs.patternType==="solid"?pattern.fields?.fgColor?.attrs:null;
    if (!a || ["1","true"].includes(a.auto)) return null;
    const rgb=a.rgb?"#"+a.rgb.slice(-6):theme.colors[Number(a.theme)];
    if (!rgb || !/^#[a-f0-9]{6}$/i.test(rgb)) return null;
    return shade(rgb,Number(a.tint??0)).slice(1).toUpperCase();
  }
  // A colour filter needs a solid foreground. A background alone selects unfilled cells in Excel.
  function record(rgb) {
    let group,after;
    const records=[];
    walk(xml,(n,p)=>{
      if (p?.name==="styleSheet" && n.name==="dxfs") group=n;
      if (p?.name==="styleSheet" && ["cellXfs","cellStyles"].includes(n.name)) after=n;
      if (p?.name==="dxfs" && n.name==="dxf") records.push(xml.slice(n.start,n.end));
    });
    const p=(group??after).prefix;
    const body=by==="fontColor"?
      '<'+p+'font><'+p+'color rgb="FF'+rgb+'"/></'+p+'font>':
      by==="colorFilter"?
      '<'+p+'fill><'+p+'patternFill patternType="solid"><'+p+'fgColor rgb="FF'+rgb+'"/><'+p+'bgColor rgb="FFFFFFFF"/></'+p+'patternFill></'+p+'fill>':
      '<'+p+'fill><'+p+'patternFill><'+p+'bgColor rgb="FF'+rgb+'"/></'+p+'patternFill></'+p+'fill>';
    const dxf="<"+p+"dxf>"+body+"</"+p+"dxf>";
    const found=records.indexOf(dxf);
    if (found>=0) return found;
    const start=group?.start??after.end,end=group?.end??after.end;
    const open=group?tag(xml,group):"<"+p+"dxfs>";
    const old=group && group.tagEnd!==group.end?xml.slice(group.tagEnd,xml.lastIndexOf("</",group.end-1)):"";
    const next=attributes(open,{count:records.length+1}).replace(/\/>$/,">")+old+dxf+"</"+p+"dxfs>";
    put(style,xml.slice(0,start)+next+xml.slice(end));
    return records.length;
  }
  function lookup(id) {
    const colors=[];
    walk(xml,(n,p)=>{
      if (n.name==="fgColor" && p?.name==="patternFill") p.rgb=n.attrs.rgb;
      if (n.name==="patternFill" && p?.name==="fill") p.rgb=n.rgb;
      if (n.name==="fill" && p?.name==="dxf") p.rgb=n.rgb;
      if (n.name==="dxf" && p?.name==="dxfs") colors.push(n.rgb);
    });
    const rgb=colors[id]?.slice(-6);
    if (!rgb) throw Error("저장된 필터 색을 확인하세요.");
    return rgb.toUpperCase();
  }
  return {color,record,lookup};
}

function areaOf(range) {
  const area=rectangle(range);
  if (area.count>4096) throw Error("셀 스타일은 한 번에 4,096셀까지 변경할 수 있습니다.");
  return area;
}
function inherited(cols,row,col) {
  return row?.attrs.s??cols.find(c=>Number(c.min)<=col+1 && Number(c.max)>=col+1)?.style??"0";
}

export function inspectStyle(bytes,name,range) {
  const sheet=openSheet(bytes,name),area=areaOf(range);
  const {xml,theme,fonts,fills,borders,cellXfs,formats}=parts(sheet);
  const address=columnName(area.left+1)+(area.top+1);
  const cols=[];
  let cell,row;
  walk(sheet.xml,(n,p)=>{
    assertWritable(n,p);
    if (n.name==="col" && p?.name==="cols") cols.push(n.attrs);
    if (n.name==="row" && Number(n.attrs.r)===area.top+1) row=n;
    if (n.name==="c" && n.attrs.r===address) cell=n;
  });
  const xf=get(cellXfs,cell?.attrs.s??inherited(cols,row,area.left));
  const font=get(fonts,xf.attrs.fontId).fields??{};
  const fill=get(fills,xf.attrs.fillId).pattern?.fields?.fgColor?.attrs;
  const enabled=n=>!!n&&!["false","0"].includes(n.attrs.val);
  const numFmtId=Number(xf.attrs.numFmtId??0);
  return {numFmtId,formatCode:formats.get(numFmtId),...inspectDetail(xf,borders[Number(xf.attrs.borderId??0)]),theme,address,scheme:font.scheme?.attrs.val??"",font:font.name?.attrs.val??"",
    auto:["1","true"].includes(font.color?.attrs.auto),script:font.vertAlign?.attrs.val??"baseline",
    underline:font.u?.attrs.val??(font.u?"single":"none"),outline:enabled(font.outline),shadow:enabled(font.shadow),
    colorIndex:Number(fill?.theme??-1),tint:Number(fill?.tint??0),
    duplicates:cellXfs.length-new Set(cellXfs.map(n=>xml.slice(n.start,n.end))).size};
}

function fontXml(xml,node,values) {
  const edits=[],extra=[];
  for (const [name,value] of Object.entries(values)) {
    const field=node.fields?.[name];
    const child=value===null?"":"<"+node.prefix+name+" "+value+"/>";
    if (field) edits.push([field.start-node.start,field.end-node.start,child]);
    else extra.push(child);
  }
  const src=xml.slice(node.start,node.end);
  if (src.endsWith("/>")) return src.slice(0,-2)+">"+extra.join("")+"</"+node.prefix+"font>";
  const end=src.lastIndexOf("</");
  edits.push([end,end,extra.join("")]);
  return splice(src,edits);
}

// numFmtId is a key, not a position in the table. Leave holes used by
// named styles or other references alone, even in sparse style sheets.
function internNumberFormat({xml,parents,formats,reserved},rule,edits) {
  const code=numberCode(rule);
  for (const [id,value] of formats) if (id>=164 && value===code) return id;
  let id=164;
  while (reserved.has(id)) id++;
  if (id>65535) throw Error("숫자 형식 ID가 부족합니다.");
  const group=parents.get("numFmts"),fonts=parents.get("fonts");
  const prefix=group?.prefix??fonts.prefix;
  const child="<"+prefix+'numFmt numFmtId="'+id+'" formatCode="'+escape(code)+'"/>';
  const endTag="</"+prefix+"numFmts>";
  if (!group) {
    edits.push([fonts.start,fonts.start,"<"+prefix+'numFmts count="1">'+child+endTag]);
  } else {
    const open=attributes(tag(xml,group),{count:formats.size+1});
    if (open.endsWith("/>")) edits.push([group.start,group.end,open.slice(0,-2)+">"+child+endTag]);
    else {
      const at=xml.lastIndexOf("</",group.end-1);
      edits.push([group.start,group.tagEnd,open],[at,at,child]);
    }
  }
  return id;
}

function compile(data,options) {
  const {xml,theme,fonts,fills,borders,cellXfs,parents}=data;
  const {scheme,auto,script,underline,fill,tint=0,merge}=options;
  if (scheme && (!["major","minor"].includes(scheme) || !theme[scheme])) throw Error("테마 글꼴을 확인하세요.");
  if (script && !["baseline","superscript","subscript"].includes(script)) throw Error("첨자 위치를 확인하세요.");
  if (underline && !["none","singleAccounting","doubleAccounting"].includes(underline)) throw Error("회계 밑줄을 확인하세요.");
  if (fill!=null && (!Number.isInteger(fill) || !theme.colors[fill])) throw Error("사용할 테마 색을 선택하세요.");
  if (!Number.isFinite(tint)||Math.abs(tint)>1 || (tint && fill==null)) throw Error("테마 색과 색조 범위를 확인하세요.");
  const {edges,alignment}=detailPatch(options,theme);
  const values={};
  if (scheme) Object.assign(values,{name:'val="'+escape(theme[scheme])+'"',scheme:'val="'+scheme+'"'});
  if (auto) values.color='auto="1"';
  if (script) values.vertAlign=script==="baseline"?null:'val="'+script+'"';
  if (underline) values.u=underline==="none"?null:'val="'+underline+'"';

  // Keep named styles and base records untouched. Intern complete XML records,
  // including alignment, protection, number format and extension elements.
  const edits=[],added={fonts:[],fills:[],borders:[],cellXfs:[]};
  function pool(name,items) {
    const lookup=new Map(),ids=[];
    let count=0;
    for (const n of items) {
      const key=xml.slice(n.start,n.end);
      if (merge && name==="cellXfs" && lookup.has(key)) {
        ids.push(lookup.get(key));
        edits.push([n.start,n.end,""]);
      } else {
        if (!lookup.has(key)) lookup.set(key,count);
        ids.push(count++);
      }
    }
    function intern(value) {
      if (!lookup.has(value)) {
        if (count>=65535) throw Error("스타일 항목 수가 너무 많습니다.");
        lookup.set(value,count++);
        added[name].push(value);
      }
      return lookup.get(value);
    }
    return {intern,ids,size:()=>count};
  }
  const fontPool=pool("fonts",fonts),fillPool=pool("fills",fills),xfPool=pool("cellXfs",cellXfs);
  const borderPool=pool("borders",borders);
  const remapped=!!edits.length;
  const numFmtId=options.numberFormat===undefined?undefined:internNumberFormat(data,options.numberFormat,edits);
  const map=new Map();
  function remap(id) {
    get(cellXfs,id);
    return xfPool.ids[Number(id)];
  }
  function style(id) {
    if (map.has(id)) return map.get(id);
    const xf=get(cellXfs,id),patch={};
    if (Object.keys(values).length) {
      const base=get(fonts,xf.attrs.fontId);
      patch.fontId=fontPool.intern(fontXml(xml,base,values));
      patch.applyFont=1;
    }
    if (fill!=null) {
      const p=parents.get("fills").prefix;
      const fg='<'+p+'fgColor theme="'+fill+'"'+(tint?' tint="'+tint+'"':"")+'/>';
      patch.fillId=fillPool.intern("<"+p+'fill><'+p+'patternFill patternType="solid">'+fg+"</"+p+"patternFill></"+p+"fill>");
      patch.applyFill=1;
    }
    if (numFmtId!==undefined) {
      patch.numFmtId=numFmtId;
      patch.applyNumberFormat=1;
    }
    if (edges) {
      patch.borderId=borderPool.intern(borderXml(xml,get(borders,xf.attrs.borderId),edges));
      patch.applyBorder=1;
    }
    if (alignment) patch.applyAlignment=1;
    const updated=Object.keys(patch).length?xfPool.intern(xfXml(xml,xf,patch,alignment)):remap(id);
    map.set(id,updated);
    return updated;
  }
  function finish() {
    for (const [name,pool] of [["fonts",fontPool],["fills",fillPool],["borders",borderPool],["cellXfs",xfPool]]) {
      const p=parents.get(name);
      if (added[name].length || pool.size()!==data[name].length)
        edits.push([p.start,p.tagEnd,attributes(tag(xml,p),{count:pool.size()})]);
      if (added[name].length) {
        const at=data[name].at(-1).end;
        edits.push([at,at,added[name].join("")]);
      }
    }
    return splice(xml,edits);
  }
  return {style,remap,finish,changed:remapped,format:numFmtId!==undefined||Object.keys(values).length>0||fill!=null||!!edges||!!alignment};
}

function updateSheet(xml,model,area) {
  const edits=[],cols=[];
  let data,dimension,nextRow=area?.top;
  const patch=(n,values)=>edits.push([n.start,n.tagEnd,attributes(tag(xml,n),values)]);
  function cells(row,r,from,to,prefix) {
    const result=[];
    for (let c=from;c<=to;c++) {
      const id=model.style(inherited(cols,row,c));
      result.push("<"+prefix+'c r="'+columnName(c+1)+(r+1)+'" s="'+id+'"/>');
    }
    return result.join("");
  }
  function rows(until,prefix) {
    const content=[];
    while (nextRow<=Math.min(until,area.bottom)) {
      const r=nextRow++;
      content.push("<"+prefix+'row r="'+(r+1)+'">'+cells(null,r,area.left,area.right,prefix)+"</"+prefix+"row>");
    }
    return content.join("");
  }
  function indexed(n,key) {
    const id=n.attrs[key];
    if (model.changed && id!==undefined && model.remap(id)!==Number(id)) return model.remap(id);
  }
  walk(xml,(n,p)=>{
    if (area) assertWritable(n,p);
    if (n.name==="dimension" && p?.name==="worksheet") dimension=n;
    if (n.name==="col" && p?.name==="cols") {
      if (area) cols.push(n.attrs);
      const style=indexed(n,"style");
      if (style!==undefined) patch(n,{style});
    }
    if (n.name==="sheetData" && p?.name==="worksheet") data=n;
    if (n.name==="c" && p?.name==="row") {
      let s=indexed(n,"s");
      if (area && Number(p.attrs.r)>area.top && Number(p.attrs.r)<=area.bottom+1) {
        const {row,col}=position(n.attrs.r);
        if (row+1!==Number(p.attrs.r) || col<=(p.prev??-1)) throw Error("셀 주소 순서를 확인하세요.");
        p.prev=col;
        const next=p.next??area.left;
        if (next<=area.right && col>next) {
          edits.push([n.start,n.start,cells(p,row,next,Math.min(area.right,col-1),n.prefix)]);
          p.grew=true;
        }
        if (col>=area.left && col<=area.right) {
          const id=model.style(n.attrs.s??inherited(cols,p,col));
          // A newly appended record can reuse the old numeric ID of a
          // duplicate. Its new formatting takes precedence over the remap.
          s=id===Number(n.attrs.s)?undefined:id;
        }
        p.next=Math.max(next,col+1);
        p.last=n.end;
      }
      if (s!==undefined) patch(n,{s});
    }
    if (n.name!=="row" || p?.name!=="sheetData") return;
    const style=indexed(n,"s"),changes=style===undefined?{}:{s:style};
    const r=Number(n.attrs.r)-1;
    if (area) {
      if (!Number.isInteger(r) || r<0 || r<=(p.prev??-1)) throw Error("행 주소 순서를 확인하세요.");
      p.prev=r;
      if (r>nextRow && nextRow<=area.bottom) edits.push([n.start,n.start,rows(r-1,p.prefix)]);
      if (r>=area.top && r<=area.bottom) {
        nextRow=r+1;
        const next=n.next??area.left;
        if (next<=area.right) {
          const more=cells(n,r,next,area.right,n.prefix);
          if (tag(xml,n).endsWith("/>")) {
            const open=attributes(tag(xml,n),{...changes,spans:null}).slice(0,-2)+">";
            edits.push([n.start,n.end,open+more+"</"+n.prefix+"row>"]);
            return;
          }
          const at=n.last??n.tagEnd;
          edits.push([at,at,more]);
          n.grew=true;
        }
        if (n.grew && n.attrs.spans) changes.spans=null;
      }
    }
    if (Object.keys(changes).length) patch(n,changes);
  });
  if (area) {
    if (!data) throw Error("시트 데이터를 찾을 수 없습니다.");
    const body=rows(area.bottom,data.prefix);
    if (tag(xml,data).endsWith("/>")) {
      edits.push([data.start,data.end,tag(xml,data).slice(0,-2)+">"+body+"</"+data.prefix+"sheetData>"]);
    } else if (body) {
      const at=xml.lastIndexOf("</",data.end-1);
      edits.push([at,at,body]);
    }
    if (dimension?.attrs.ref) {
      const old=rectangle(dimension.attrs.ref);
      const start=columnName(Math.min(area.left,old.left)+1)+(Math.min(area.top,old.top)+1);
      const end=columnName(Math.max(area.right,old.right)+1)+(Math.max(area.bottom,old.bottom)+1);
      if (area.left<old.left || area.right>old.right || area.top<old.top || area.bottom>old.bottom)
        patch(dimension,{ref:start+":"+end});
    }
  }
  return splice(xml,edits);
}

// Paste copies one component between existing XFs. Keep shared styles
// immutable and reuse a complete matching record where possible.
export function pasteStyles(sheet) {
  const {xml,cellXfs,parents,style}=parts(sheet);
  const records=new Map(cellXfs.map((n,i)=>[xml.slice(n.start,n.end),i]));
  const added=[];
  function combine(source,destination,keepBorder) {
    const src=get(cellXfs,source),dst=get(cellXfs,destination);
    const base=keepBorder?src:dst;
    const patch=keepBorder
      ?{borderId:dst.attrs.borderId??0,applyBorder:dst.attrs.applyBorder??1}
      :{numFmtId:src.attrs.numFmtId??0,applyNumberFormat:1};
    const record=xfXml(xml,base,patch,null);
    if (!records.has(record)) {
      const id=cellXfs.length+added.length;
      if (id>=65535) throw Error("셀 서식이 너무 많습니다.");
      records.set(record,id);
      added.push(record);
    }
    return records.get(record);
  }
  function finish(put) {
    if (!added.length) return;
    const group=parents.get("cellXfs"),at=cellXfs.at(-1).end;
    put(style,splice(xml,[
      [group.start,group.tagEnd,attributes(tag(xml,group),{count:cellXfs.length+added.length})],
      [at,at,added.join("")]
    ]));
  }
  return {combine,finish};
}

// Create missing cells in order without changing values or existing styles.
export function materializeRange(xml,area) {
  return updateSheet(xml,{style:id=>Number(id??0)},area);
}

export function editStyle(bytes,name,range,options) {
  const sheet=openSheet(bytes,name),area=areaOf(range);
  const info=parts(sheet),model=compile(info,options);
  const changed=new Map();
  if (!model.format && !model.changed) return bytes;
  for (const path of info.sheets) {
    const target=path===sheet.path && model.format;
    if (!target && !model.changed) continue;
    const xml=sheet.read(path);
    const next=updateSheet(xml,model,target?area:null);
    if (next!==xml) changed.set(path,strToU8(next));
  }
  const styles=model.finish();
  if (styles!==info.xml) changed.set(info.style,strToU8(styles));
  if (!changed.size) return bytes;
  const partsOut=Object.create(null);
  for (const path of sheet.zip.entries.keys()) partsOut[path]=changed.get(path)??sheet.zip.readEntryBytes(path);
  return zipSync(partsOut,{level:6});
}
