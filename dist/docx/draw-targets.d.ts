import type { InkCoordinate } from 'ooxml-core/drawingml';
import type { DocxInk } from 'ooxml-core/docx';
import type { EditorView } from 'prosemirror-view';
/** One ink drawing on a page, with the strokes the lasso holds in it. */
export interface InkTarget {
    pos: number;
    ink: DocxInk;
    /** The node's `ink` attribute when it was found: a later edit of the drawing invalidates it. */
    attr: string;
    element: HTMLElement;
    sheet: HTMLElement;
    blockId: string;
    indexes: number[];
}
/** The zoom of a page: its drawn width over its layout width. */
export declare const scaleOf: (element: HTMLElement) => number;
/**
 * The ink drawings on the pages whose box `test` accepts. `editable` leaves out ink read only in
 * part (`DocxInk.truncated`), whose strokes the tools must not change.
 */
export declare function inkTargets(view: EditorView, pages: HTMLElement | undefined, test: (rect: DOMRect) => boolean, editable: boolean): InkTarget[];
/** Whether the drawing a target was found on is still there, unchanged. */
export declare const stillThere: (view: EditorView, target: InkTarget) => boolean;
/** A client point in an ink drawing's own coordinates (and the factor for lengths). */
export declare function localPoint(target: InkTarget, point: InkCoordinate): {
    point: InkCoordinate;
    factor: number;
};
/** How a target's own coordinates map onto its page (CSS pixels from the page's corner). */
export declare function pageMapping(target: InkTarget): {
    ox: number;
    oy: number;
    kx: number;
    ky: number;
};
/** The page under a client point. */
export declare function sheetAt(pages: HTMLElement | undefined, point: InkCoordinate): HTMLElement | undefined;
/**
 * The body paragraph a drawing at `top` (client) on `sheet` anchors to: the last line above it, or
 * the page's first. Only paragraphs of the body itself: a float anchored in a table cell is laid
 * out from the cell, so page offsets would put it somewhere else.
 */
export declare function bodyAnchor(view: EditorView, sheet: HTMLElement, top: number): string | undefined;
