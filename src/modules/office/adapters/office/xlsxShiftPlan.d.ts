export type ShiftCommand="xlsx.841"|"xlsx.842"|"xlsx.843"|"xlsx.844"|"xlsx.845"|"xlsx.846"|"xlsx.847"|"xlsx.848"|"xlsx.849"|"xlsx.850";
export type ShiftRequest={command:ShiftCommand;range:string;destination?:string};
export type ShiftKind={line:boolean;row:boolean;axis:"row"|"column";move:boolean;remove:boolean;visible:boolean};
export const shiftLabels:Record<ShiftCommand,string>;
export function shiftKind(command:ShiftCommand):ShiftKind;
export function shiftPlan(request:ShiftRequest):ShiftKind & {first:number;last:number;target?:number};
