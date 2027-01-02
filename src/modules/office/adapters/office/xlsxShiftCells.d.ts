import type {ShiftRequest} from "./xlsxShiftPlan.js";
export function shiftCells(bytes:Uint8Array,name:string,request:ShiftRequest):Uint8Array;
export function editStructure(bytes:Uint8Array,name:string,request:ShiftRequest):Promise<Uint8Array>;
