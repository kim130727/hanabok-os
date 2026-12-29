export function safeLink(value: string | null): boolean;
export function downloadName(title: string, extension: string): string;
export const imageBytes: number;
export const totalPixels: number;
export function rasterPixels(bytes: Uint8Array, format: string): number;
export function inlineImagePixels(src: string | null): number;
