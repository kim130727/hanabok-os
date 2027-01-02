export interface ExternalIndex {
  names:Set<string>;
  records:string[];
}
export function readExternalIndex(bytes:Uint8Array):ExternalIndex;
export function assertExternalPreserved(original:ExternalIndex,bytes:Uint8Array):Uint8Array;
