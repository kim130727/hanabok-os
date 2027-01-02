export interface CalculationPolicy {
  mode:"auto"|"autoNoTable"|"manual";
  iterate:boolean;
  count:number;
  delta:number;
}
export type CalculationRequest=CalculationPolicy & {scope:"all"|"sheet"|"rebuild"};
export function calculationPolicy(bytes:Uint8Array):CalculationPolicy;
export function policyError(options:CalculationPolicy):string;
export interface CalculationProgress {label:string;done?:number;total?:number}
export function calculateWorkbook(bytes:Uint8Array,active:string,request:CalculationRequest,progress?:(update:CalculationProgress)=>void):Promise<Uint8Array>;
