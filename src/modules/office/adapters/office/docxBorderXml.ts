import {tableDocument} from "./docxCellXml";
import {W,child,children,attr,ensure,set} from "./docxTableXml";
import {blank,borderPlan,type Face,type Side,type Point,type Draft,type Line} from "./docxBorders";

function palette(bytes?:Uint8Array) {
  const colors:Record<string,string>={};
  if (!bytes) return colors;
  const theme=new DOMParser().parseFromString(new TextDecoder().decode(bytes),"application/xml");
  const scheme=theme.getElementsByTagNameNS("http://schemas.openxmlformats.org/drawingml/2006/main","clrScheme")[0];
  for (const item of Array.from(scheme?.children??[])) {
    if (!/^accent[1-6]$/.test(item.localName)) continue;
    const c=item.firstElementChild;
    const rgb=c?.getAttribute(c.localName==="sysClr"?"lastClr":"val");
    if (rgb&&/^[a-f0-9]{6}$/i.test(rgb)) colors[item.localName]=rgb.toUpperCase();
  }
  return colors;
}

function key(b:Element|undefined,side:Side) {
  const logical=side==="left"?"start":side==="right"?"end":"";
  return logical&&child(b,logical)?logical:side;
}
function read(e:Element,colors:Record<string,string>):Line {
  const theme=attr(e,"themeColor");
  const color=attr(e,"color")||"auto";
  const plain=!attr(e,"themeTint")&&!attr(e,"themeShade")&&Object.hasOwn(colors,theme);
  return {style:attr(e,"val"),pt:String(Number(attr(e,"sz")||4)/8),
    color:plain?colors[theme]:color,theme:plain?theme:""};
}

function write(tr:Element,face:Face,line:Line) {
  const tc=children(tr,"tc")[face.cell];
  const b=ensure(ensure(tc,"tcPr"),"tcBorders");
  const k=key(b,face.side);
  const e=ensure(b,k);
  if (k!==face.side) child(b,face.side)?.remove();
  for (const a of ["themeColor","themeTint","themeShade","sz","color"]) e.removeAttributeNS(W,a);
  set(e,"val",line.style);
  if (line.style==="nil") return;
  set(e,"sz",Number(line.pt)*8);
  set(e,"color",line.color);
  if (line.theme) set(e,"themeColor",line.theme);
}

export function borderSource(bytes:Uint8Array,selection:Parameters<typeof tableDocument>[1]) {
  const {tables,selected,zip,elements,copy}=tableDocument(bytes,selection,true);
  const colors=palette(zip.readEntryBytes("word/theme/theme1.xml")??undefined);
  const rows=elements.map(t=>children(t,"tr"));
  return {tables,selected,colors,
    line(index:number,{row,cell,side}:Face):Line {
      const tr=rows[index][row],tc=children(tr,"tc")[cell];
      const b=child(child(tc,"tcPr"),"tcBorders");
      const direct=child(b,key(b,side));
      if (direct&&attr(direct,"val")!=="none") return read(direct,colors);
      const table=tables[index],c=table.rows[row].cells[cell];
      const inherited=(side==="left"&&c.column>0)||(side==="right"&&c.column+c.span<table.grid.length)?"insideV":
        (side==="top"&&row>0)||(side==="bottom"&&row<table.rows.length-1)?"insideH":side;
      for (const props of [child(tr,"tblPrEx"),child(elements[index],"tblPr")]) {
        const borders=child(props,"tblBorders");
        const e=child(borders,inherited===side?key(borders,side):inherited);
        if (e&&attr(e,"val")!=="none") return read(e,colors);
      }
      return {...blank,style:"none"};
    },
    createCopy(index:number,p:Point,draft:Draft,sync:boolean) {
      const changes=borderPlan(tables[index],p,draft,sync);
      if (!changes.length) throw Error("변경할 선을 선택하세요.");
      return copy(index,tbl=>{
        const trs=children(tbl,"tr");
        for (const {face,line} of changes) {
          if (line.theme&&colors[line.theme]!==line.color) throw Error("문서 테마색을 확인하세요.");
          write(trs[face.row],face,line);
        }
      });
    }};
}
export type BorderSource=ReturnType<typeof borderSource>;
