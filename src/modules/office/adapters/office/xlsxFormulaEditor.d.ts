type Span={start:number;end:number};
type Change=Span & {text:string};
type Ref={sheetId:string;range:{kind:"a1";a1:string}};
export type TraceTarget={sheetId:string;point:{row:number;col:number}};
export function formulaContext(text:string,caret:number,separator?:string):{name:string;args:Span[];index:number;pair:number[]|null};
export function changeSeparator(text:string,from:string,to:string):string;
export function cycleReference(text:string,start:number,end:number):Change;
export function insertText(text:string,start:number,end:number,fragment:string):Change;
export function sheetReference(name:string,input:string):string;
export function traceError(formula:string,sheetId:string,address:string,sheets:{sheetId:string;name:string}[],
  read:(cells:Ref[])=>Promise<{formula:string|null;value:{kind:string}}[]>):Promise<TraceTarget>;
