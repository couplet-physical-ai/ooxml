/**
 * `text-build-spans` - framework-agnostic spec for rendering a staged text
 * build (by paragraph / word / letter).
 *
 * `expandTextBuildAnimations` splits one animation into per-paragraph,
 * per-word or per-character sub-animations keyed `<elementId>::p0` /
 * `::w0-3` / `::c0-7`. Something then has to split the RENDERED text the same
 * way and attach each sub-animation to its own span, or the build has no
 * visible effect and the whole box fades as one.
 *
 * React did that inline in JSX, which left the other four bindings with no
 * by-letter animation at all. This module returns the split as plain data so
 * every binding can render it with its own primitives - the same shape as
 * `notesSegmentsToSpans`.
 *
 * @module render/text-build-spans
 */
import type { ElementAnimationState } from './animation-timeline-types.js';
/** A styled run of text, as the bindings' paragraph models already hold it. */
export interface TextBuildRun<TStyle> {
    text: string;
    style?: TStyle;
}
/** One rendered piece of a staged text build. */
export interface TextBuildSpan<TStyle = unknown> {
    /**
     * The sub-animation id (`<elementId>::c0-3`), or `undefined` for the
     * whitespace between words, which is emitted verbatim and never animated.
     */
    animId?: string;
    /** The text this span renders. */
    text: string;
    /** True when the sub-animation says the piece is not visible yet. */
    hidden: boolean;
    /** The CSS `animation` shorthand to apply, when one is running. */
    cssAnimation?: string;
    /**
     * The style of the run this piece came from, passed straight through. A
     * build splits the text but must not flatten its formatting: without this a
     * bold or coloured run turns plain for the duration of the animation.
     */
    style?: TStyle;
}
/** How a paragraph's text is split for its build. */
export type TextBuildGranularity = 'paragraph' | 'word' | 'char';
/** The spec for one paragraph of a staged text build. */
export interface TextBuildSpec<TStyle = unknown> {
    granularity: TextBuildGranularity;
    /** For a paragraph-level build, the single wrapper's id. */
    animId?: string;
    hidden?: boolean;
    cssAnimation?: string;
    /** For word/char builds, the pieces in render order. */
    spans?: TextBuildSpan<TStyle>[];
}
/**
 * Resolve how a paragraph should be split, or `undefined` when no staged build
 * targets it (the overwhelmingly common case - callers render normally then).
 *
 * Detection mirrors the ids `expandTextBuildAnimations` emits: a paragraph
 * build registers `::p<i>`, a word build `::w<i>-0`, a char build `::c<i>-0`.
 *
 * @param elementId - The owning element's id.
 * @param paraIndex - Index of this paragraph within the element's text.
 * @param runs      - The paragraph's styled runs, in order.
 * @param states    - Live sub-element animation states for the slide.
 */
export declare function buildTextBuildSpec<TStyle>(elementId: string, paraIndex: number, runs: ReadonlyArray<TextBuildRun<TStyle>>, states: ReadonlyMap<string, ElementAnimationState> | undefined): TextBuildSpec<TStyle> | undefined;
/**
 * The inline style a {@link TextBuildSpan} (or a paragraph-level spec) needs.
 * Returned as a plain record so each binding can apply it however it applies
 * styles; `display: inline` keeps the wrapper from breaking text layout.
 */
export declare function textBuildSpanStyle(span: {
    hidden?: boolean;
    cssAnimation?: string;
    style?: unknown;
}): Record<string, string>;
//# sourceMappingURL=text-build-spans.d.ts.map