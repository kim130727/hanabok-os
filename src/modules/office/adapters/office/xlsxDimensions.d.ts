export type Axis="row"|"column";
export type DimensionChange={axis:Axis; mode:"show"|"size"|"standard";range:string;value:number};
export function changeDimensions(bytes:Uint8Array,name:string,change:DimensionChange):Uint8Array;
export function columnName(n:number):string;
export function lineBounds(axis:Axis,text:string):[number,number];
export function parseSize(axis:Axis,value:number):number;
