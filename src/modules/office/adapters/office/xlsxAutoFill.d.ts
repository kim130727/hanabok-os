export type FillMode="values"|"formats"|"extend"|"custom"|"days"|"months"|"quarters"|"growth"|"workdays"|"interpolate";
export type FillRequest={source:string;end:string;mode:FillMode;list?:string;rate?:number};
export const fillModes:readonly (readonly [FillMode,string])[];
export function fillPlan(request:FillRequest):{source:{a1:string};target:{a1:string;count:number};sign:number};
export function autoFill(bytes:Uint8Array,name:string,request:FillRequest):Promise<Uint8Array>;
