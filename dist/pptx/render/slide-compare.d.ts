/**
 * slide-compare  -  pure, framework-agnostic slide-diff engine shared by every
 * binding (React / Vue / Angular).
 *
 * Provides two entry points over the same element-diff core:
 *   - `comparePresentation(base, compare)`  -  diffs two full `PptxData` documents
 *     (the React surface).
 *   - `compareSlides(base, compare)`  -  diffs two `PptxSlide[]` arrays directly
 *     (the Vue editor-foundation surface), plus `compareSlide` for a single
 *     slide pair and `diffSlideElements` for the flattened element trees.
 *
 * DOM-free and side-effect-free.
 */
import type { PptxData, PptxElement, PptxSlide } from 'ooxml-core/pptx';
export type SlideDiffStatus = 'added' | 'removed' | 'changed' | 'unchanged';
export type ElementChangeKind = 'added' | 'removed' | 'moved' | 'resized' | 'textChanged';
export interface ElementChange {
    elementId: string;
    label: string;
    kind: ElementChangeKind;
    /** English sentence; bindings show {@link describeElementChange} so it is translated. */
    description: string;
    /** Dictionary key of the sentence (`pptx.compare.change.*`), with its `{{name}}` values. */
    descriptionKey?: string;
    descriptionParams?: Readonly<Record<string, string | number>>;
    /** The element the sentence names, so its label is spelled in the viewer's language. */
    descriptionElement?: {
        type: string;
        text?: string;
        id: string;
    };
}
export interface SlideDiff {
    status: SlideDiffStatus;
    /** Index in the base (current) presentation, or -1 for added slides. */
    baseIndex: number;
    /** Index in the compare (other) presentation, or -1 for removed slides. */
    compareIndex: number;
    /** The base slide data (undefined for added slides). */
    baseSlide?: PptxSlide;
    /** The compare slide data (undefined for removed slides). */
    compareSlide?: PptxSlide;
    /** Per-element changes when status is `changed`. */
    changes: ElementChange[];
}
export interface CompareResult {
    diffs: SlideDiff[];
    baseSlideCount: number;
    compareSlideCount: number;
    addedCount: number;
    removedCount: number;
    changedCount: number;
    unchangedCount: number;
}
/**
 * Diff the (flattened) element trees of two slides into a list of changes:
 * added / removed elements, plus moved / resized / text-changed for elements
 * present in both. Matching is by stable element `id`.
 */
export declare function diffSlideElements(baseElements: PptxElement[], compareElements: PptxElement[]): ElementChange[];
/**
 * Diff a single base/compare slide pair, producing element changes plus
 * background- and notes-level changes. Returns the change list (empty when the
 * slides are equivalent within tolerance).
 */
export declare function compareSlide(base: PptxSlide, compare: PptxSlide): ElementChange[];
/**
 * Compare two slide arrays position-by-position, producing a {@link SlideDiff}
 * per slot: `removed` (only in base), `added` (only in compare), `changed`
 * (both present with differences), or `unchanged`.
 */
export declare function compareSlides(base: PptxSlide[], compare: PptxSlide[]): CompareResult;
/**
 * Compare two full `PptxData` documents position-by-position. Mirrors
 * {@link compareSlides} but accepts `PptxData` and folds background/notes
 * changes into each `changed` slide's change list (the React surface).
 */
export declare function comparePresentation(base: PptxData, compare: PptxData): CompareResult;
/** Accept one slide-level comparison result without mutating the current deck. */
export declare function applyAcceptSlide(slides: readonly PptxSlide[], diff: SlideDiff): PptxSlide[];
/** Accept every slide-level comparison result in stable index order. */
export declare function applyAcceptAllSlides(slides: readonly PptxSlide[], compareResult: CompareResult): PptxSlide[];
//# sourceMappingURL=slide-compare.d.ts.map