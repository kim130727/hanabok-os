export type MergeInfo={merged:string;multiple:boolean;exact:boolean;warning:string};
export type MergeAction="merge"|"unmerge"|"copy"|"row"|"column";
export type MergeRequest={action:MergeAction;destination?:string};
export function mergeInfo(bytes:Uint8Array,name:string,range:string):MergeInfo;
export function editMerge(bytes:Uint8Array,name:string,range:string,request:MergeRequest):Promise<Uint8Array>;
