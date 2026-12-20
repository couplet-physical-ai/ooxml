/**
 * Copy shapes to the system clipboard as well as the viewer's own clipboard: PowerPoint offers
 * other applications a picture of the selection and its text, so a copied shape can be pasted
 * into a chat, a mail or an image editor. The viewer keeps its in-memory element snapshot for
 * pasting back into a deck. Other apps can receive PNG, plain text, HTML and RTF.
 *
 * Best effort and quiet: a browser without the asynchronous Clipboard API, a denied permission
 * or a failed rendering never throws and never blocks the internal copy. Nothing is sent
 * anywhere; the image is rendered locally from the mounted slide.
 *
 * @module render/system-clipboard-copy
 */
import type { PptxElement } from 'ooxml-core/pptx';
/** What reached the system clipboard. */
export type SystemClipboardCopyStatus = 'image-and-text' | 'text' | 'unavailable' | 'failed';
/** The clipboard surface used (a test seam; defaults to `navigator.clipboard`). */
export interface SystemClipboardTarget {
    write?: (items: ClipboardItem[]) => Promise<void>;
    writeText?: (text: string) => Promise<void>;
}
interface ClipboardItemConstructor {
    new (items: Record<string, Blob | PromiseLike<Blob>>): ClipboardItem;
    supports?: (type: string) => boolean;
}
/** The plain text PowerPoint puts beside copied shapes: each shape's text, one per line. */
export declare function elementsClipboardText(elements: readonly PptxElement[]): string;
/**
 * Write `text` and, when given, the PNG `image` (a promise, so the write starts inside the user
 * gesture while the picture renders) to the system clipboard. Falls back to text alone when the
 * image is unsupported or fails.
 */
export declare function writeSystemClipboard(input: {
    text: string;
    image?: Promise<Blob | null>;
    elements?: readonly PptxElement[];
}, target?: SystemClipboardTarget | undefined, Item?: ClipboardItemConstructor | undefined): Promise<SystemClipboardCopyStatus>;
/** Renders one mounted element node to a PNG data URL (each binding's picture rasteriser). */
export type ElementNodeRasterizer = (node: HTMLElement, elementId: string) => Promise<string | null>;
/**
 * A PNG of the selected elements as they are drawn on the canvas: one rendering per element,
 * placed by its on-screen box into the selection's bounding box. `null` when nothing is mounted.
 */
export declare function renderSelectionPng(doc: Document, elementIds: readonly string[], rasterize: ElementNodeRasterizer, scale?: number): Promise<Blob | null>;
/**
 * The system half of Copy for slide elements: their text and, when a rasteriser is given, a
 * picture of them. Call it from the copy command, after the internal snapshot is taken.
 */
export declare function copyElementsToSystemClipboard(input: {
    elements: readonly PptxElement[];
    doc?: Document;
    rasterize?: ElementNodeRasterizer;
    target?: SystemClipboardTarget;
}): Promise<SystemClipboardCopyStatus>;
export {};
//# sourceMappingURL=system-clipboard-copy.d.ts.map