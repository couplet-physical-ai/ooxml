import { type VisioTextMeasurer } from 'ooxml-core/visio';
import type { FaceAdvances } from './worker-fonts.js';
/** The part of a 2D canvas context that measuring needs; a worker's OffscreenCanvas has it too. */
export interface MeasureContext {
    font: string;
    fontKerning?: string;
    measureText(text: string): {
        width: number;
    };
}
/** The CSS font shorthand the measurer (and the page's advance tables) measure a style with. */
export declare const measureFont: (family: string, bold: boolean, italic: boolean, fallback?: string, px?: number) => string;
/** Whether `unit` is one run of shaped letters ({@link measuredUnits} pieces of several code points). */
export declare const isShapedRun: (unit: string) => boolean;
/** The browser measurer, with the page's advances for host `FontFace` families. */
export interface BrowserTextMeasurer extends VisioTextMeasurer {
    /** Characters in a `FontFace` family that no advance covered, since this was last cleared. */
    readonly missing: Set<string>;
    /**
     * While set, a character in {@link missing} measures {@link PROVISIONAL} em instead of making
     * the text unmeasurable, so one pass of an edit finds every character it needs.
     */
    provisional: boolean;
    /** More of the page's advances (`worker-fonts.ts`). */
    add(advances: readonly FaceAdvances[]): void;
}
/**
 * Measures text with the browser's fonts for what the core's own tables do not cover (other
 * families, italics, non-ASCII text). Visio's TEXTWIDTH adds up each code point's own advance
 * (recorded with Visio 16 through its COM automation: no kerning, no ligatures, a combining mark
 * adds its own advance, usually none, and a character outside the BMP one advance), so the text is
 * measured one code point at a time, except a run of shaped letters (Arabic, Indic, ...), which
 * Visio shapes and which is measured whole, at the shared reference size and scaled
 * (fonts/reference-measure), where hinting and the browser's size rounding no longer show.
 *
 * A canvas silently draws a missing font with a fallback, which would measure a wrong size: a
 * family counts as installed only when it measures differently from both generic fallbacks, and
 * anything else is reported as not measurable. Superscript, subscript and small caps are not
 * measured either.
 *
 * `advances` are per-character advances the page measured for a host `FontFace` the worker
 * cannot load itself (`worker-fonts.ts`). A family they cover is measured only with them, never
 * the canvas (which cannot see the page's face); a character they lack is noted in `missing`.
 */
export declare function createCanvasTextMeasurer(context: MeasureContext | null, advances?: readonly FaceAdvances[]): BrowserTextMeasurer;
/** At most this many characters are asked of the page at once. */
export declare const MAX_TOP_UP = 4096;
/**
 * Runs an edit (`run`) with `measurer`, asking the page (`ask`) for the advances of the
 * characters in host `FontFace` families that it lacked, and running the edit again with them.
 * The first passes measure unknown characters provisionally, so each finds every character it
 * needs; the last pass, and any pass that lacked nothing, is the result. A character the page
 * cannot measure is not asked again and leaves its text unmeasured (the saved size stays).
 */
export declare function runMeasured<T>(run: () => Promise<T>, measurer: BrowserTextMeasurer | undefined, ask: (characters: string[]) => Promise<readonly FaceAdvances[]>): Promise<T>;
/**
 * Give the core a browser measurer where a canvas exists (the page, or a worker with
 * OffscreenCanvas), with the page's `advances` for host `FontFace`s (see
 * {@link createCanvasTextMeasurer}), which need no canvas. Without either the core measures only
 * what its own tables cover.
 */
export declare function installBrowserTextMeasurer(advances?: readonly FaceAdvances[]): BrowserTextMeasurer | undefined;
