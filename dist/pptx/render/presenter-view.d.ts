/**
 * presenter-view.ts: pure presenter-view helpers shared across bindings.
 *
 * Time formatting, notes font-size clamping, and rich-text notes -> render-spec
 * conversion. DOM-free; each binding renders the returned `NotesSpan[]` spec
 * into its own `<span>`/`<br>` nodes.
 */
import type { TextSegment } from 'ooxml-core/pptx';
import type { PresentationPointerTool } from './presentation-session-types.js';
/**
 * Whether a click on the presenter console's current-slide pane should advance
 * the show.
 *
 * PowerPoint's presenter console advances when you click the big slide, which
 * is how presenters actually drive a deck - the Next button and the keyboard
 * are the fallbacks, not the primary control. The exception is an active
 * drawing tool: pen, highlighter and eraser own the pointer, so clicking then
 * annotates instead of jumping the deck out from under the stroke. The laser
 * only tracks the cursor and does not consume clicks, so it still advances.
 */
export declare function presenterPaneAdvancesOnClick(tool: PresentationPointerTool | undefined): boolean;
/** Minimum font size (px) for speaker notes in presenter view. */
export declare const NOTES_FONT_SIZE_MIN = 10;
/** Maximum font size (px) for speaker notes in presenter view. */
export declare const NOTES_FONT_SIZE_MAX = 32;
/** Step increment (px) when increasing/decreasing notes font size. */
export declare const NOTES_FONT_SIZE_STEP = 2;
/** Default font size (px) for speaker notes. */
export declare const NOTES_FONT_SIZE_DEFAULT = 14;
/** Clamp a notes font size to the allowed range. */
export declare function clampNotesFontSize(size: number): number;
/** Format a Date as a locale time string (HH:MM:SS). */
export declare function formatTime(date: Date): string;
/**
 * Format a millisecond duration as `MM:SS`, or `HH:MM:SS` once the elapsed time
 * reaches one hour.
 */
export declare function formatElapsed(elapsedMs: number): string;
/** A render-spec node for a rich-text notes segment. */
export type NotesSpan = {
    kind: 'break';
    key: string;
} | {
    kind: 'text';
    key: string;
    text: string;
    style: Record<string, string>;
};
/**
 * Convert rich-text notes segments into a framework-agnostic render spec. Each
 * binding maps each entry to a `<br>` or styled `<span>`.
 */
export declare function notesSegmentsToSpans(segments: TextSegment[]): NotesSpan[];
//# sourceMappingURL=presenter-view.d.ts.map