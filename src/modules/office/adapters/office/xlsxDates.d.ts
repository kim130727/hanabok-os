export function uses1904(bytes:Uint8Array):boolean;
export function setDateSystem(bytes:Uint8Array, next:boolean):Uint8Array;
export function calendarText(value:number,date1904:boolean):string|null;
export function elapsedDays(input:string):number|null;
export function dateCommit(input:string,date1904?:boolean):{action:"replace";input:string}|null;
export function negativeDisplay(value:number, pattern:string|null, date1904:boolean):string|null;
