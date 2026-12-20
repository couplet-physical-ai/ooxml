import { type VisioDocument, type VisioMaster } from 'ooxml-core/visio';
import type { Master } from './stencil-catalog.js';
/** The stencil of the drawing's own masters, as Visio's Document Stencil. */
export declare const DOCUMENT_STENCIL_ID = "document";
export declare const DOCUMENT_STENCIL_NAME = "Document Stencil";
/** `data-master` and drag payload prefix of a document master; the rest is the master ID. */
export declare const DOCUMENT_MASTER_PREFIX = "document:";
/** Masters drawn in the Shapes window; a drawing with more lists the first ones. */
export declare const DOCUMENT_MASTER_LIMIT = 200;
/** What the Shapes window shows for one drawing. */
export interface ShapesDocument {
    /** Changes when the list has to be drawn again. */
    key: string;
    /** The document stencil's masters; empty when the drawing has none. */
    masters: readonly Master[];
    /** Built-in stencils the drawing docks (its Stencil windows), in window order. */
    docked: readonly string[];
    /** Docked stencil files with no built-in counterpart, by file name: listed, not openable. */
    unavailable: readonly string[];
    /** Masters beyond `DOCUMENT_MASTER_LIMIT` that are not listed. */
    omitted: number;
}
export declare const EMPTY_SHAPES_DOCUMENT: ShapesDocument;
/** The drawing's master for a `document:<id>` master id. */
export declare function documentMaster(model: VisioDocument | null | undefined, id: string): VisioMaster | undefined;
/**
 * The master drawn alone, cropped to its shapes: the page renderer over a page that holds only
 * the master, without its text, as Visio's stencil icons are. Nothing when it cannot be drawn.
 */
export declare function masterPreview(master: VisioMaster): SVGSVGElement | undefined;
/** The Shapes window content of a drawing: its document stencil and the stencils it docks. */
export declare function shapesDocument(model: VisioDocument | null | undefined): ShapesDocument;
/** The Shapes window section of a docked stencil file that has no built-in stand-in. */
export declare function unavailableStencil(doc: Document, file: string, t: (text: string) => string): HTMLElement;
