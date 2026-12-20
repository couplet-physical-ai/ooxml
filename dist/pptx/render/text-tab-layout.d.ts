/**
 * Real tab-stop layout for text runs containing `\t` characters (framework-agnostic).
 *
 * OOXML `a:tab` stops carry a position, an alignment (`l`/`ctr`/`r`/`dec`) and an
 * optional leader glyph (`dot`/`hyphen`/`underscore`). A plain CSS `tab-size` can
 * only advance by a fixed width and ignores both alignment and leaders (see
 * `computeTabSize` in `text-body-layout.ts`), so TOC-style rows
 * (label ....... 12) render wrong.
 *
 * This module computes a measured inline layout: each text piece (the run of
 * characters between two tabs) gets a resolved left offset honouring the
 * applicable tab stop's alignment, and the gap before it is filled with the
 * leader glyph. `computeTabbedLayout` is the pure positioning maths (unit
 * tested directly); `measureTextWidth` / `fillLeader` do the canvas
 * measurement every binding shares (a `<canvas>` 2D context works identically
 * in every browser environment, so this is not React-specific despite living
 * only in React before this extraction).
 *
 * This was React-only: the other four bindings fell back to the block-level
 * `tab-size` for every run containing a tab, so a deck's table-of-contents
 * slide lost its dot leaders and right-aligned page numbers in Vue, Angular,
 * Svelte and Vanilla.
 */
import type { TextStyle } from 'ooxml-core/pptx';
import type { RunFontSpec } from './text-metric-tracking.js';
export type TabAlign = 'l' | 'ctr' | 'r' | 'dec';
export type TabLeader = 'none' | 'dot' | 'hyphen' | 'underscore';
/** One parsed `a:tabLst/a:tab` entry, in px from the text-body left edge. */
export type TabStopSpec = NonNullable<TextStyle['tabStops']>[number];
/** A single laid-out piece of a tabbed line (raw numeric layout). */
export interface TabbedPiece {
    /** The run of characters between this tab and the next (or line end). */
    text: string;
    /** Resolved left offset in px where the text starts. */
    left: number;
    /** Width in px of the leader gap preceding this piece (0 for the first). */
    leaderWidth: number;
    /** Leader glyph to repeat across the gap, or `''` for none. */
    leaderChar: string;
}
/** Context needed to lay out a tabbed line (measurement font + parsed stops). */
export interface TabRenderContext {
    tabStops: TabStopSpec[];
    /** Default tab interval in px (from `a:pPr/@defTabSz`). */
    defaultTabSize: number;
    /** Canvas `font` shorthand used to measure piece widths. */
    font: string;
    /**
     * The same font, as a {@link RunFontSpec}, so a caller can compute PowerPoint's
     * advance-width grid correction (`resolveTrackedTextWidth` /
     * `resolveMetricTrackingPx` in `text-metric-tracking.ts`) for a tab piece
     * without re-deriving bold/italic/size from the canvas font string.
     */
    runFont: RunFontSpec;
    /** The run language's decimal separator, the anchor for `dec` stops. */
    decimalSeparator?: string;
    /** Whether the paragraph is right-to-left (stops measured from the right). */
    rtl?: boolean;
    /** The run is small caps (`a:rPr/@cap="small"`, with its `@baseline`): see `text-run-small-caps`. */
    smallCaps?: {
        baseline: number | undefined;
    };
}
/** Direction and locale inputs for {@link computeTabbedLayout}. */
export interface TabbedLayoutOptions {
    decimalSeparator?: string;
    rtl?: boolean;
}
/**
 * Build a {@link TabRenderContext} for a run, or `undefined` when the run has
 * no explicit tab stops (in which case a plain CSS `tab-size` already handles
 * left tabs and no measured layout is needed).
 */
export declare function buildTabContext(tabStops: TabStopSpec[] | undefined, defaultTabSize: number | undefined, fontSizePx: number, fontFamily: string, bold: boolean, italic: boolean, options?: {
    language?: string | undefined;
    rtl?: boolean | undefined;
    smallCaps?: {
        baseline: number | undefined;
    } | undefined;
}): TabRenderContext | undefined;
/** Map an OOXML leader token to the glyph used to fill the leader gap. */
export declare function leaderGlyph(leader: TabLeader | undefined): string;
/**
 * Compute the laid-out pieces for a single line split on `\t`.
 *
 * `segments` is the result of `line.split('\t')`; `segments[0]` is the text
 * before the first tab and is always placed at `left = 0`. `measure` returns
 * the rendered width in px of a given string in the run's font.
 */
export declare function computeTabbedLayout(segments: string[], tabStops: TabStopSpec[], measure: (text: string) => number, defaultTabSize: number, options?: TabbedLayoutOptions): TabbedPiece[];
/** Measure the rendered px width of `text` in the given canvas `font`. */
export declare function measureTextWidth(text: string, font: string): number;
/**
 * Build a leader string long enough to fill `width` px (clipped by the
 * caller's CSS `overflow: hidden`), measuring the glyph with `measure` rather
 * than a fixed canvas font so this stays testable without a real DOM.
 */
export declare function fillLeaderWithMeasure(glyph: string, width: number, measure: (text: string) => number): string;
/** Build a leader string long enough to fill `width` px, then clip via CSS. */
export declare function fillLeader(glyph: string, width: number, font: string): string;
//# sourceMappingURL=text-tab-layout.d.ts.map