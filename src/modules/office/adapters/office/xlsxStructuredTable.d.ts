export type TableMode="rows"|"column"|"rename"|"delete"|"count"|"average"|"min"|"max"|"custom"|"unfilter";
export type TableInfo={
  sheetId:string;sheet:string;name:string;columns:string[];totals:number;filtered:boolean;
  area:{top:number;bottom:number;left:number;right:number;rows:number;cols:number;count:number;a1:string};
};
export type TableRequest={table:string;range:string;mode:TableMode;index:number;header?:string;formula?:string;count?:number};
export function tableIndex(bytes:Uint8Array):TableInfo[];
export function tableHeaderError(columns:string[],index:number,input:string):string;
export function editTable(bytes:Uint8Array,name:string,request:TableRequest):Promise<Uint8Array>;
export function expandTableInputs(original:Uint8Array,bytes:Uint8Array,tables:TableInfo[]):Promise<Uint8Array>;
