export type PasteMode="add"|"subtract"|"multiply"|"divide"|"values"|"formulas"|"widths"|"noBorders"|"notes"|"validation";
export type PasteRequest={source:string;destination:string;mode:PasteMode};
export const pasteModes:readonly (readonly [PasteMode,string])[];
export function pastePlan(request:PasteRequest):{source:{a1:string};target:{a1:string;count:number}};
export function pasteSpecial(bytes:Uint8Array,name:string,request:PasteRequest):Promise<Uint8Array>;
