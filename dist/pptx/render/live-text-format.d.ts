/**
 * Formatting while text is being typed.
 *
 * The inline text editors are uncontrolled: what is on screen reaches the model only when the edit
 * ends. A formatting command built from the model therefore carries the text from before the edit,
 * and writing it loses what was typed. {@link liveTextFormatPatch} makes the same change again
 * over the text in the open editor, on the selected characters when there are any, and shows the
 * result there. Every binding passes its formatting patches through it before it writes them.
 *
 * @module render/live-text-format
 */
import type { PptxElement, TextSegment, TextStyle } from 'ooxml-core/pptx';
import type { InlineTextEditSnapshot } from './inline-list-types.js';
import type { InlineTextSelection } from './inline-selection-utils.js';
/**
 * The range `start`..`end` of the editor's text as positions in `segments`. Counted in characters,
 * not through the rendered run indexes, which no longer match the runs once text was typed.
 */
export declare function selectionFromTextRange(segments: readonly TextSegment[], start: number, end: number): InlineTextSelection | null;
/**
 * The characters selected in the open plain editor, as positions in `segments`, its live runs;
 * undefined when no plain editor holds the selection.
 */
export declare function readLiveTextSelection(segments: readonly TextSegment[] | undefined): InlineTextSelection | null | undefined;
/**
 * Show `element`, already changed over the live text, in its open plain editor. For a command that
 * rewrites the runs itself, such as Change Case, in a binding that does not redraw the editor.
 */
export declare function showLiveText(element: PptxElement, selection: InlineTextSelection | null): void;
/** The text-style change `patch` makes on `element`: as it was described, else what differs. */
export declare function textChangeOf(element: PptxElement, patch: Partial<PptxElement>): Partial<TextStyle> | undefined;
/**
 * `patch`, a formatting patch for `element`, made over the text being typed into it instead of the
 * text in the model. `snapshot` is the rich draft of an open list editor; the caller shows the
 * returned runs in it. With no editor open, or a patch that brings its own text or no text
 * formatting, `patch` comes back as it is.
 */
export declare function liveTextFormatPatch(element: PptxElement, patch: Partial<PptxElement>, snapshot?: InlineTextEditSnapshot): Partial<PptxElement>;
/** An open list editor's rich draft, as its binding exposes it. */
export interface LiveListSession {
    /** The current draft of the element, if its list editor is open. */
    read: () => InlineTextEditSnapshot | undefined;
    /** Show a formatted draft in the editor; false when it cannot take it. */
    format: (snapshot: InlineTextEditSnapshot) => boolean;
}
/**
 * {@link liveTextFormatPatch} with an open list editor's draft read and redrawn through `session`.
 * Undefined when that editor cannot take the change now, so nothing may be written.
 */
export declare function formatLiveText(element: PptxElement, patch: Partial<PptxElement>, session?: LiveListSession): Partial<PptxElement> | undefined;
/**
 * `element` as a formatting control should read it: while characters are selected in its open
 * inline editor, only those runs, with the first one's style as the text style. A toggle or a size
 * step starts from that. For reading only: never write what comes back.
 */
export declare function elementAtLiveSelection<E extends PptxElement>(element: E): E;
//# sourceMappingURL=live-text-format.d.ts.map