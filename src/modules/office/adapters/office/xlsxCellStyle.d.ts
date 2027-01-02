import type {NumberRule} from "./xlsxNumberFormat.js";
export type BorderSide="left"|"right"|"top"|"bottom"|"diagonalDown"|"diagonalUp";
export type BorderBrush={style:"double"|"thick"|"thin"|"dotted";rgb?:string;theme?:number};
export type StylePatch={
  numberFormat?:NumberRule;
  edges?:Partial<Record<BorderSide,BorderBrush|null>>;
  rotation?:number;vertical?:"top"|"center"|"bottom"|"distributed";
  horizontal?:"general"|"centerContinuous"|"justify"|"distributed";
  shrinkToFit?:boolean;readingOrder?:0|1|2;
  scheme?:"major"|"minor";auto?:boolean;script?:"baseline"|"superscript"|"subscript";
  underline?:"none"|"singleAccounting"|"doubleAccounting";fill?:number;tint?:number;merge?:boolean;
};
export type StyleInfo={
  numFmtId:number;formatCode?:string;
  edges:Partial<Record<BorderSide,{style:string;rgb?:string;theme?:number;tint?:number}>>;
  rotation:number;vertical:string;horizontal:string;readingOrder:number;shrinkToFit:boolean;
  theme:{major:string;minor:string;colors:string[]};address:string;scheme:string;font:string;
  auto:boolean;script:string;underline:string;outline:boolean;shadow:boolean;colorIndex:number;tint:number;duplicates:number;
};
export function shade(rgb:string,tint:number):string;
export function inspectStyle(bytes:Uint8Array,name:string,range:string):StyleInfo;
export function editStyle(bytes:Uint8Array,name:string,range:string,options:StylePatch):Uint8Array;
