/**
 * The WRITE half of Outline view: turn a keystroke into a new deck.
 *
 * Pure and total: `applyOutlineEdit` takes the slides it is given and returns
 * new slides, never mutating the input. That shape is deliberate. Every binding
 * already has a history mechanism that watches its slide state, so handing back
 * a fresh `PptxSlide[]` makes undo/redo work through the machinery each binding
 * already has instead of asking five of them to grow an outline-specific
 * history path.
 *
 * What is intentionally NOT implemented, so nobody reads its absence as a bug:
 *
 * **Tab on a title row does nothing.** In PowerPoint, demoting a title merges
 * that slide into the one above it and promoting a top-level bullet splits a
 * new slide out. Both are safe there because PowerPoint's outline owns the
 * whole slide. Here a slide carries arbitrary elements (images, charts, tables,
 * ink) that the outline cannot see, so merging two slides would silently
 * destroy content the user never had on screen. Levels move within a body,
 * slides are created by Enter on a title, and nothing in this view deletes a
 * slide.
 *
 * @module render/outline-view-edit
 */
import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';
import type { OutlinePara } from './outline-view.js';
/** One outline edit, always addressed by a row key rather than a position. */
export type OutlineEdit = 
/** Replace a row's text (a keystroke, a paste, an IME commit). */
{
    type: 'setText';
    key: string;
    text: string;
}
/** Demote (`delta: 1`) or promote (`delta: -1`) a body row one level. */
 | {
    type: 'indent';
    key: string;
    delta: number;
}
/** Enter: a new body line, or on a title row a new slide. */
 | {
    type: 'insertAfter';
    key: string;
};
/** Optional injection points, so tests get deterministic ids and layout. */
export interface OutlineEditOptions {
    /** Overrides the id scheme for created slides and elements. */
    idGenerator?: () => string;
    /** Canvas size the created title element is laid out against. */
    canvas?: {
        width: number;
        height: number;
    };
}
/** The deck after an edit, plus where the caret and the editor should go. */
export interface OutlineEditResult {
    slides: PptxSlide[];
    /** False when the edit was a no-op, so a binding can skip a history push. */
    changed: boolean;
    /** Row that should hold focus afterwards, or `null` to leave focus alone. */
    focusKey: string | null;
    /** Slide the editor should make active, so leaving the outline lands there. */
    activeSlideIndex: number;
}
/** The subset of a keyboard event the outline needs. */
export interface OutlineKeyInput {
    key: string;
    shiftKey?: boolean;
    ctrlKey?: boolean;
    metaKey?: boolean;
    altKey?: boolean;
    /** While an input method is choosing or accepting text. */
    isComposing?: boolean;
}
/** What a binding should do with a key press inside an outline row. */
export interface OutlineKeyHandling {
    edit: OutlineEdit | null;
    /** Cancel the browser default: Tab would otherwise leave the row entirely. */
    preventDefault: boolean;
}
/**
 * Translate a key press inside an outline row into an edit.
 *
 * Both of PowerPoint's spellings are honoured: bare Tab / Shift+Tab, and the
 * Alt+Shift+Arrow chords that work anywhere in PowerPoint's outline. Anything
 * with Ctrl or Meta is left alone so the browser keeps its own shortcuts, and
 * so Ctrl+Z reaches the binding's undo rather than being eaten here.
 */
export declare function mapOutlineKey(input: OutlineKeyInput, rowKey: string): OutlineKeyHandling;
/**
 * Write paragraphs back onto an element, returning a new element.
 *
 * `element.text` is rewritten from the row text, which means it no longer
 * carries the bullet glyphs core prefixes on load. That is correct rather than
 * lossy: `textSegments` is what both the renderer and the save writer read when
 * it exists, and the glyph is re-derived from the paragraph's own bullet
 * properties, which travel on the preserved marker segment.
 */
export declare function writeElementParagraphs(element: PptxElement, paragraphs: readonly OutlinePara[]): PptxElement;
/**
 * Apply one outline edit to a deck.
 *
 * Always returns a result, never throws: a key that no longer resolves (the row
 * was removed by a concurrent collaborator, or the deck reloaded under the
 * pane) yields `changed: false` rather than an exception thrown at someone who
 * was only typing.
 */
export declare function applyOutlineEdit(slides: readonly PptxSlide[], edit: OutlineEdit, options?: OutlineEditOptions): OutlineEditResult;
//# sourceMappingURL=outline-view-edit.d.ts.map