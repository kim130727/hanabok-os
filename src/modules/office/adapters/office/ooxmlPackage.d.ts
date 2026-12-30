export function inspectOoxmlPackage(
  input: Uint8Array,
  expectedFormat: "docx" | "xlsx" | "pptx",
): { ok: boolean; errors: string[]; securityFlags: {hasVbaMacros:boolean;hasOleObjects:boolean}; readPartText(name: string): string | null };

export function readZipEntries(input: Uint8Array, overrides?: {maxTotalUncompressedBytes?: number}): {
  entries: Map<string, unknown>;
  readEntryBytes(name: string): Uint8Array | null;
};

export function resolveRelTarget(relsPath:string,target:string):string;
