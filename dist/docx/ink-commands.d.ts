import type { InkBox, InkShape, InkStroke } from 'ooxml-core/drawingml';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
/** Where on a page a drawing goes: the page-relative box and the paragraph that anchors it. */
export interface PagePlacement {
    blockId: string;
    /** CSS pixels from the page's top-left corner. */
    box: InkBox;
}
/** The position of the paragraph with block id `blockId` in the body, or undefined. */
export declare function paragraphStart(doc: ProseMirrorNode, blockId: string): number | undefined;
/**
 * Adds strokes drawn on a page (page coordinates) as a new floating ink drawing anchored to
 * `place.blockId`. Returns the position of the new node, or undefined when it cannot go there.
 */
export declare function insertInk(view: EditorView, strokes: readonly InkStroke[], place: Omit<PagePlacement, 'box'> & {
    name?: string;
}): number | undefined;
/** The page box of a floating ink drawing, when it is placed from the page. */
export declare function inkPageBox(node: ProseMirrorNode): InkBox | undefined;
/**
 * Adds `strokes` (page coordinates) to the page-placed ink at `pos`, growing its box, as Word
 * collects strokes drawn one after another into one ink drawing. False when it is not such ink.
 */
export declare function appendInk(view: EditorView, pos: number, strokes: readonly InkStroke[]): boolean;
/** New strokes for ink drawings (drawing coordinates); a drawing left with none is deleted. */
export interface InkEdit {
    pos: number;
    strokes: readonly InkStroke[];
}
/**
 * Applies stroke edits as one step, each drawing's box fitted to what it keeps. An eraser gesture
 * passes `group` after its first edit, so the gesture is one undo step, and `fit: false` while the
 * pointer moves (the pages still show the boxes it is erasing against); `fitInk` fits them at the
 * end. Returns the transaction, to map positions through.
 */
export declare function applyInkEdits(view: EditorView, edits: readonly InkEdit[], options?: {
    group?: boolean;
    fit?: boolean;
}): Transaction | undefined;
/**
 * Fits the boxes of the ink drawings at `positions` to their strokes, in the undo step of the
 * edit dispatched at `time` (the eraser gesture's last), however long the pointer rested since.
 */
export declare function fitInk(view: EditorView, positions: Iterable<number>, time: number): void;
/**
 * Ink to Shape as one step: the recognised strokes leave their drawings (`edits`) and each shape
 * (page coordinates) goes on the page, anchored to its paragraph.
 */
export declare function convertInkToShapes(view: EditorView, edits: readonly InkEdit[], shapes: readonly {
    shape: InkShape;
    blockId: string;
}[]): boolean;
