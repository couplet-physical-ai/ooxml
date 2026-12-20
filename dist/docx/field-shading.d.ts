import type { EditorCore } from './editor-core.js';
/** A range Print Layout draws over the text: its box class, and the CSS part a host styles. */
export interface ShadedRange {
    from: number;
    to: number;
    className: string;
    part?: string;
    /** `block`: one box over the range's lines, edge to edge of their text area. */
    box?: 'block';
}
/**
 * The ranges Print Layout shades for `fieldShading`, computed again only when the document, the
 * option or (for `'selected'`) the selection changes, since the pages are drawn again on every
 * scroll.
 */
export declare function fieldShading(core: EditorCore): () => readonly ShadedRange[];
/** The ranges of the host's `decorations`, computed again when the document or the list changes. */
export declare function decorationShading(core: EditorCore): () => readonly ShadedRange[];
