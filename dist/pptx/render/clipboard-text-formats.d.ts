import type { PptxElement } from 'ooxml-core/pptx';
export type ClipboardFormats = Record<string, Blob | Promise<Blob>>;
/** Keep the first write in the user gesture. A failed preview must never
 * prevent copying the package, or displace a working picture with HTML. */
export declare function writeClipboardFormats(write: (formats: ClipboardFormats) => Promise<void>, base: ClipboardFormats, rich: Record<string, Blob>, picture?: Promise<Blob>): Promise<boolean>;
/** The Clipboard API can reject an entire item for one unsupported type.
 * Only offer optional types explicitly advertised by this browser. */
export declare function clipboardTextFormats(item: {
    supports?: (type: string) => boolean;
} | undefined, slides: readonly (readonly PptxElement[])[]): Record<string, Blob>;
//# sourceMappingURL=clipboard-text-formats.d.ts.map