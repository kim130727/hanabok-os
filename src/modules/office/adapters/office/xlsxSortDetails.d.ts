export type SortBy="value"|"cellColor"|"fontColor"|"icon"|"custom";
export type SortRequest={
  range:string;key:string;by:SortBy;horizontal?:boolean;header?:boolean;descending?:boolean;
  sample?:string;list?:string;caseSensitive?:boolean;numericText?:boolean;
  blanksFirst?:boolean;errorsFirst?:boolean;
};
export function sortPlan(request:SortRequest):{area:{a1:string};keyRange:string;count:number};
export function sortDetails(bytes:Uint8Array,name:string,request:SortRequest):Promise<Uint8Array>;
