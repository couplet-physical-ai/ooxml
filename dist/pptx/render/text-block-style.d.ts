/**
 * The single text-BODY (block) style builder every binding renders text with.
 *
 * Why this exists: React's `getTextStyleForElement` and the four near-identical
 * `getTextBlockStyle` copies in the Vue / Angular / Svelte / Vanilla bindings
 * had drifted apart, and the drift was invisible to a screenshot-level parity
 * test. The copies never read `a:normAutofit` (a title authored
 * `fontScale="70000"` painted 43% too large in four of five bindings) and never
 * read `a:bodyPr/@wrap="none"` (a no-wrap line wrapped to three lines), plus
 * they omitted the default font declaration, the italic padding nudge and the
 * body margin/indent pair. One builder, five callers, no drift.
 *
 * The result is a neutral CSS record (camelCase keys, plain values), never a
 * framework's `CSSProperties`, so each binding casts or maps it into its own
 * style binding. Lengths are emitted as bare numbers by default (React's
 * convention, and what its unit tests assert); bindings whose style binding
 * does not add units pass `pxLengths: true`.
 */
import type { PptxElement } from 'ooxml-core/pptx';
/** A neutral CSS record: camelCase property names, plain CSS values. */
export type TextBlockStyle = Record<string, string | number>;
/** Knobs the five bindings differ on; everything else is identical for all. */
export interface TextBlockStyleOptions {
    /**
     * Opt in to the `a:linkedTxbx` flow (clip chain members). Off by default:
     * PowerPoint ignores the link and does not clip.
     */
    linkedFlow?: boolean;
    /**
     * Colour used when the element authors none. React threads its
     * theme-resolved default here; the other bindings pass their own constant.
     */
    fallbackColor?: string;
    /**
     * Emit the body BOX as well as its typography: size, `white-space` /
     * `word-break`, and everything `buildTextBodyLayoutStyle` decides (columns,
     * the `a:bodyPr/@anchor` justification, `@anchorCtr`, `tab-size`, kinsoku),
     * plus the `@rot` transform. React composes the same shared decisions onto a
     * separate layer in `getTextLayoutStyle`; the other four fold them into this
     * one style.
     */
    bodyLayout?: boolean;
    /**
     * Emit lengths as `"12px"` strings rather than the bare `12` React's JSX
     * style prop unit-suffixes for us. Vue / Angular / Svelte / Vanilla style
     * bindings all assign the value verbatim, so a bare number is dropped.
     */
    pxLengths?: boolean;
}
/**
 * Build the CSS for one element's text body.
 *
 * Covers colour (including the hyperlink override), alignment and direction,
 * the font declaration, decorations, line height, body insets, the
 * element-level margin/indent fallback, vertical writing modes,
 * `wrap="none"`, and the `a:normAutofit` / `spAutoFit` font scale.
 *
 * Returns just `{ color }` for an element with no text properties, so a caller
 * can spread the result unconditionally.
 */
export declare function buildTextBlockStyle(element: PptxElement, options?: TextBlockStyleOptions): TextBlockStyle;
//# sourceMappingURL=text-block-style.d.ts.map