import type { Stencil } from './stencil-catalog.js';
import { type StencilFiles } from './stencil-files.js';
/** What a stencil file picker offers; Visio's own stencils are .vssx, and the rest is refused by name. */
export declare const STENCIL_FILE_ACCEPT = ".vssx,.vssm,.vstx,.vstm,.vsdx,.vsdm,.vss,.vst";
/**
 * The hidden file input behind More Shapes > Open Stencil and the line that says why a file could
 * not be opened. `opened` runs for each stencil that was read.
 */
export declare function stencilFilePicker(doc: Document, files: StencilFiles, opened: (stencil: Stencil) => void, t: (text: string) => string): {
    input: HTMLInputElement;
    status: HTMLParagraphElement;
    open: () => void;
};
