import type {XlsxAsyncEditorApi,XlsxPluginSelection} from "@betteroffice/xlsx-react";
import type {Separators} from "./xlsxCellInput.js";
export type Steps=Parameters<XlsxAsyncEditorApi["applyEdits"]>[0]["steps"];
export type Rect={top:number;bottom:number;left:number;right:number;rows:number;cols:number;count:number;a1:string};
export function selectionText(cells:NonNullable<NonNullable<XlsxPluginSelection>["cells"]>):string;
export function rectangle(input:string):Rect;
export function editSteps(sheetId:string,rect:Rect,action:"fill"|"format",value:string,separators:Separators,date1904:boolean):Steps;
