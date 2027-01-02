type Point={row:number;col:number};
interface SpillSheet {name:string;arrays:unknown[]}
type Decision={action:"refuse";message:string}|{action:"replace";input:string};
export type SpillRequest={scope:"spill";point:Point;input:string};
export function spillIndex(bytes:Uint8Array):SpillSheet[];
export function preserveSpills(bytes:Uint8Array,index:SpillSheet[]):Uint8Array;
export function spillDecision(list:unknown[],point:Point,input:string):Decision|{action:"spill"}|undefined;
export function guardSpill(list:unknown[],point:Point,input:string):Decision|undefined;
export function originalSpill(formula:string):string|undefined;
export function containsArray(list:unknown[],selection:{anchor:Point;focus:Point}):boolean;
