/**
 * Framework-agnostic export-progress maths shared by the React, Vue, and Angular
 * bindings. A long export (multi-slide PDF/GIF/video) iterates per slide; this
 * module maps a `(current, total)` slide cursor onto the 0-100 percentage the
 * progress modal renders, and builds the matching "slide N of M" status label.
 *
 * Keeping the mapping here means every binding shows identical progress
 * behaviour (the same phase split, the same final 95/100 reserved tail) without
 * re-deriving the arithmetic in each export handler.
 */
import type { ChromeTranslate } from './chrome-controls-state.js';
/** `pptx-ui-export-progress` state: the bindings pass their export modal's own values. */
export interface ExportProgressViewState {
    open: boolean;
    /** Translated heading (for example "Export as PDF"). */
    title: string;
    /** Percent done, 0-100. */
    progress: number;
    /** Translated status line; "Processing..." when absent or empty. */
    status?: string | undefined;
    translate?: ChromeTranslate;
}
/** Reserved tail percentages for the post-capture assembly/save phase. */
export declare const EXPORT_ASSEMBLING_PERCENT = 95;
export declare const EXPORT_DONE_PERCENT = 100;
/** Clamp an arbitrary number into the inclusive `[0, 100]` integer range. */
export declare function clampPercent(value: number): number;
/**
 * Map a per-slide cursor onto a percentage that fills a band `[0, span]`.
 *
 * @param current - Zero-based index of the slide about to be processed.
 * @param total   - Total slide count (guarded against zero).
 * @param span    - Upper bound of the band to fill (default 90, leaving a tail
 *                  for the assembly/save phase). Pass 45 for a two-phase export
 *                  (capture then record), then offset the record phase by 45.
 */
export declare function slideProgressPercent(current: number, total: number, span?: number): number;
/**
 * Map the recording phase of a two-phase (capture + record) export onto the
 * upper half of the bar: capture fills `[0, 45]`, recording fills `[45, 90]`.
 */
export declare function recordProgressPercent(current: number, total: number): number;
/**
 * Build a localisable "{verb} slide N of M" status label. `current` is
 * zero-based (matching the export loop cursor); the label shows the 1-based
 * slide number.
 */
export declare function slideStatusLabel(verb: string, current: number, total: number): string;
/** The cooperative-cancellation error every export loop throws on abort. */
export declare function exportAbortError(): DOMException;
/** True when an error is the `AbortError` produced by {@link exportAbortError}. */
export declare function isExportAbortError(err: unknown): boolean;
//# sourceMappingURL=export-progress.d.ts.map