/**
 * `animation-timeline-text-build-pieces`: the per-letter / per-word split
 * used by text-build expansion (`animation-timeline-text-build`), plus the
 * segment-count type and composite-id separator both modules share. Split out
 * to keep each module under the repo's file-size guideline.
 *
 * @module render/animation-timeline-text-build-pieces
 */
import type { PptxNativeAnimation } from 'ooxml-core/pptx';
/** Paragraph / word / character counts used to expand text-build animations. */
export interface TextBuildSegmentCounts {
    /** Number of paragraphs in the text body. */
    paragraphCount: number;
    /** Number of words per paragraph (undefined when not needed). */
    wordCounts?: number[];
    /** Number of characters per paragraph (undefined when not needed). */
    charCounts?: number[];
    /**
     * 0-based outline level per paragraph (`a:p/@lvl`, `TextSegment.paragraphLevel`),
     * used by a `bldLvl`-aware "by paragraph" build to decide which paragraphs
     * open their own click step. Absent entries default to level 0.
     */
    paragraphLevels?: number[];
}
/**
 * Separator used between element ID and sub-element identifier
 * in composite animation target IDs (e.g. `"shape3::p0"`).
 */
export declare const TEXT_BUILD_ID_SEP = "::";
/**
 * Stagger (ms) between consecutive sub-elements of an `p:iterate` build.
 *
 * `p:tmAbs` is already milliseconds; `p:tmPct` is a percentage of the effect's
 * own duration in 1000ths of a percent (PowerPoint's default is `10000`, i.e.
 * 10%). A ZERO interval is meaningful: PowerPoint plays "by letter" with a 0%
 * delay as all letters simultaneously, so `0` must be returned as `0` (every
 * piece starts together), NOT collapsed to `undefined`. Falling through to the
 * `undefined` sequential fallback chained each letter after the previous one's
 * full duration, turning an instant reveal into a multi-second crawl that also
 * pushed every later effect in the group tens of seconds out (issue #132).
 * Returns `undefined` only when the animation is not iterate-driven at all, so
 * the caller keeps the slide-build defaults.
 */
export declare function iterateStaggerMs(anim: PptxNativeAnimation, durationMs: number): number | undefined;
/** A `<baseId>::p<N>` paragraph-scoped target id, split into its parts. */
export interface ParagraphScopedTarget {
    baseId: string;
    paragraph: number;
}
/** Parse a paragraph-scoped composite target id (`shape3::p1`), if it is one. */
export declare function parseParagraphScopedTarget(targetId: string): ParagraphScopedTarget | undefined;
/**
 * The within-paragraph granularity an effect's own `p:iterate` asks for, or
 * `undefined` when it animates the text as one object (`type="el"`, or absent).
 *
 * This is INDEPENDENT of `p:bldP/@build`: the slide build says how the text is
 * grouped into steps ("by paragraph"), while `p:iterate` says how each step is
 * subdivided in time ("by letter"). PowerPoint composes the two; reading only
 * the build type made a by-paragraph credit line authored to ripple in letter by
 * letter appear as one solid block (issue #106).
 */
export declare function iterateGranularity(anim: Pick<PptxNativeAnimation, 'iterate'>): 'byChar' | 'byWord' | undefined;
/**
 * Piece pacing for a split with no `p:iterate` interval (a plain `p:bldP`
 * by-word / by-letter build): each piece plays a shortened effect, chained
 * end to end with a small gap.
 */
export declare function fallbackPiecePacing(kind: 'byChar' | 'byWord', baseDuration: number): {
    durationMs: number;
    staggerMs: number;
};
/** Per-piece sub-element id prefix and per-paragraph piece count for a split. */
export declare function pieceCounts(kind: 'byChar' | 'byWord', counts: TextBuildSegmentCounts): {
    token: 'c' | 'w';
    perParagraph: number[];
};
/**
 * Emit one staggered sub-animation per letter / word.
 *
 * An `p:iterate` build overlaps: every piece runs the FULL effect duration and
 * merely starts `stagger` later than the one before, which is what makes
 * PowerPoint's "by letter" read as a ripple. `withPrevious` steps accumulate
 * their delay from the previous step's START, so passing the bare interval as
 * each step's delay yields `base + i * stagger`. The slide-build (`p:bldP`) path
 * keeps its original end-to-end pacing.
 *
 * With `onlyParagraph` the split is limited to that one paragraph: that is how
 * PowerPoint writes each step of a "By paragraph" build (one effect per
 * paragraph, scoped by `p:txEl/p:pRg`). A by-paragraph build carried by ONE
 * whole-shape effect goes through `emitParagraphGroupRipple` instead.
 */
export declare function emitStaggeredPieces(anim: PptxNativeAnimation, kind: 'byChar' | 'byWord', counts: TextBuildSegmentCounts, output: PptxNativeAnimation[], onlyParagraph?: ParagraphScopedTarget): void;
//# sourceMappingURL=animation-timeline-text-build-pieces.d.ts.map