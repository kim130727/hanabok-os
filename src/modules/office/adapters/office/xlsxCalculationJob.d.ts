import type {SpillRequest} from "./xlsxSpill.js";
import type {CalculationRequest,CalculationProgress} from "./xlsxCalculation.js";
export function runCalculation(bytes:Uint8Array,active:string,request:CalculationRequest|SpillRequest,
  signal:AbortSignal,progress:(update:CalculationProgress)=>void):Promise<Uint8Array>;
