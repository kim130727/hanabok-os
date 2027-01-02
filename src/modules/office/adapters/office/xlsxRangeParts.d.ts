import type {Rect,Steps} from "./xlsxRangeEdit.js";
export function lineSteps(bytes:Uint8Array,name:string,sheetId:string,rect:Rect,action:"row"|"column"):Steps;
export function clearAnnotation(bytes:Uint8Array,name:string,rect:Rect,action:"note"|"link"):Uint8Array;
