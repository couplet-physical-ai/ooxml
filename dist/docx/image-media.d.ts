import { type Node as ProseMirrorNode } from 'prosemirror-model';
import type { Decoration, EditorView, NodeView } from 'prosemirror-view';
import type { DocumentModel, ThemeCatalog } from 'ooxml-core/docx';
import type { EditorLocale } from './localization.js';
/**
 * Resolves inline picture bytes (kept off the JSON model by docx-core) into URLs: object URLs for
 * raster pictures, opaque-origin `data:` URLs for SVG ones (see `pictureUrl`). URLs are cached per
 * package part and revoked together when the owning editor releases the cache.
 */
export declare class ImageMediaCache {
    private readonly lookup;
    private readonly urls;
    private readonly listeners;
    constructor(lookup: (partName: string) => Uint8Array | undefined);
    urlFor(partName: string, contentType: string): string | undefined;
    release(): void;
    /** Refresh mounted images when their bytes arrive after the document reference. */
    refresh(): void;
    onChange(listener: () => void): () => void;
}
export interface ImageNodeViewOptions {
    /** Opens Format Picture for the picture at `pos` (double-click). */
    editPicture?(pos: number): void;
    /** Opens Edit Data for the selected chart (double-click on a chart). */
    editChart?(): void;
    /** The widest a picture may be resized to, in CSS pixels. */
    maxWidth?(): number;
    /** The document theme, for resolving SmartArt and chart colours. */
    theme?(): ThemeCatalog | undefined;
    /** The document, whose styles a text box's paragraphs are drawn with. */
    model?(): DocumentModel | undefined;
    /** The editor's locale, for the notes beside a SmartArt. */
    locale?(): EditorLocale;
    /** What a verified signature put on the signature line `spec` (JSON), drawn over its picture. */
    signedLine?(spec: string): HTMLElement | undefined;
    /** Opens the Sign dialog for the signature line `spec` (double-click, as in Word). */
    signLine?(spec: string): void;
}
/**
 * Sets a picture's or chart's size in the document, keeping every other attribute and the node
 * selected; one undo step. Saving writes the size to the drawing's `wp:extent` (and `a:ext`).
 */
export declare function resizePicture(view: EditorView, pos: number, widthPx: number, heightPx: number): void;
/**
 * Renders pictures from package media and, for editable real pictures, adds Word's proportional
 * corner resize handle. The new size is applied as one step when the pointer is released.
 */
export declare function imageNodeView(cache: ImageMediaCache, options?: ImageNodeViewOptions): (node: ProseMirrorNode, view: EditorView, getPos: () => number | undefined, decorations?: readonly Decoration[]) => NodeView;
