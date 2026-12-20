/**
 * Text warp / WordArt logic: Vue port of the React
 * `viewer/utils/warp-path-generators.ts` + `text-warp-classifier.ts`.
 *
 * Pure, framework-agnostic helpers that classify an OOXML `prstTxWarp` preset
 * and build the SVG path `d` attribute for a single warped text baseline.
 *
 * A text element signals WordArt via `element.textStyle.textWarpPreset`
 * (`a:bodyPr/a:prstTxWarp/@prst`), with optional `textWarpAdj` / `textWarpAdj2`
 * adjustment values (raw OOXML 1/60000th units). Use {@link hasTextWarp} to
 * detect a warped element and {@link shouldUseSvgWarp} to decide whether the
 * SVG `<textPath>` renderer applies.
 */
import type { PptxElement, PptxTextWarpPreset, TextSegment } from 'ooxml-core/pptx';
import { buildWarpPath } from 'ooxml-core/drawingml';
export { buildWarpPath, cascadeUpPath, cascadeDownPath, WARP_PATH_GENERATORS, } from 'ooxml-core/drawingml';
export type { WarpPathGenerator } from 'ooxml-core/drawingml';
/**
 * Rendering-strategy category for a warp preset.
 *  - `path`:     renders along an SVG `<textPath>` (arcs, waves, circles,
 *                slant/fade/cascade, …)
 *  - `envelope`: the text block stretched between a top and a bottom curve
 *                (plain/inflate/deflate/can). Also
 *                renders along an SVG `<textPath>`; kept as its own category
 *                for documentation/grouping only (see {@link ENVELOPE_PRESETS}).
 *  - `simple`:   unused (kept for API stability; no preset classifies here
 *                any more, see {@link SIMPLE_PRESETS}).
 *  - `none`:     no warp (`textNoShape`, unknown)
 *
 * Every classified preset (`path` and `envelope` alike) should be routed to
 * SVG `<textPath>` rendering via {@link shouldUseSvgWarp}; a binding that
 * instead branches on this category to decide path-vs-CSS-transform will
 * wrongly fall back to a flat CSS-transform approximation for the `envelope`
 * family. Use `shouldUseSvgWarp` for that decision, not `classifyTextWarp`.
 */
export type WarpCategory = 'path' | 'envelope' | 'simple' | 'none';
/**
 * Classify a warp preset into a rendering-strategy category.
 *
 * Returns `'none'` for empty/unknown presets so callers can skip rendering
 * without an explicit allowlist check.
 */
export declare function classifyTextWarp(preset: string | undefined): WarpCategory;
/** All classified warp presets (excludes `none`). */
export declare const ALL_CLASSIFIED_PRESETS: ReadonlySet<string>;
/** A single warp/WordArt paragraph: the runs that flow along one baseline. */
export interface WarpParagraph {
    /** Text segments belonging to this paragraph (no paragraph-break segments). */
    segments: TextSegment[];
}
/** Minimal element shape the warp paragraph splitter needs. */
export interface WarpTextSource {
    text?: string;
    textSegments?: TextSegment[];
}
/**
 * Optional per-segment transform applied while grouping. Returns the segment to
 * emit for the given input segment; callers use it to substitute field text
 * (slide number / date / footer …). Returning the same segment is a no-op.
 */
export type WarpSegmentTransform = (segment: TextSegment) => TextSegment;
/**
 * Group an element's `textSegments` into paragraphs delimited by paragraph
 * SEPARATOR segments (the break markers themselves are excluded): see
 * {@link isParagraphSeparatorSegment} for what counts as one. A caller that
 * checked only `isParagraphBreak` here used to miss the far more common
 * slide-load case (a bare `text: '\n'` segment with no flag at all), so a
 * freshly-opened multi-paragraph WordArt block never split into separate
 * lines: the literal `"\n"` fell into the first paragraph's own run list and
 * was measured and rendered as its own glyph, which also flipped the
 * vertical ordering of a multi-line envelope (paragraph 2's text ended up
 * sharing paragraph 1's line instead of occupying its own band).
 *
 * Falls back to a single synthetic paragraph carrying `element.text` when no
 * segments are present, and to an empty array when there is neither text nor
 * segments.
 *
 * When `transform` is supplied each non-break segment is passed through it
 * before being collected; this is how the React renderer substitutes field
 * values (slide number, date, footer, …) into warped text. The transform is a
 * separate concern kept out of this pure splitter so Vue/Angular can call it
 * without pulling in field-substitution logic.
 *
 * @param source    Element (or element-like) carrying `text` / `textSegments`.
 * @param transform Optional per-segment substitution callback.
 */
export declare function groupIntoParagraphs(source: WarpTextSource, transform?: WarpSegmentTransform): WarpParagraph[];
/** Presets that require SVG textPath rendering (all others fall back to flat). */
export declare const SVG_WARP_PRESETS: ReadonlySet<string>;
/** Returns `true` when the preset should use SVG `<textPath>` rendering. */
export declare function shouldUseSvgWarp(preset: PptxTextWarpPreset | undefined): boolean;
/**
 * Predicate: does this element carry a WordArt/text-warp preset that the SVG
 * `<textPath>` renderer should handle? The warp field lives on
 * `element.textStyle.textWarpPreset`.
 */
export declare function hasTextWarp(element: PptxElement): boolean;
/**
 * Alias for {@link buildWarpPath}, kept under the original React/Angular symbol
 * name (`getWarpPath`) so binding renderers can import it directly from shared
 * without renaming their call sites.
 */
export declare const getWarpPath: typeof buildWarpPath;
/**
 * Framework-agnostic CSS-transform approximation for a warp preset.
 *
 * `path` presets render along an SVG `<textPath>`; `envelope`/`simple`
 * presets cannot bend individual glyphs, so the visual effect is hinted with
 * a `transform` (perspective / rotateX / rotateY / skew / scale) plus the
 * `transform-origin` that anchors it. Port of the React `getEnvelopeCssTransform`
 * + `getSimpleCssTransform` generators (`viewer/utils/text-warp-classifier.ts`)
 * and the simpler `getTextWarpStyle` map (`viewer/utils/text-warp-css.tsx`).
 */
export interface WarpCssTransform {
    /** The CSS `transform` value. */
    transform: string;
    /** The CSS `transform-origin` value. */
    transformOrigin: string;
}
/**
 * CSS-transform approximation for an `envelope` preset (inflate/deflate/can).
 *
 * Envelope warps distort text non-uniformly (e.g. inflate widens the middle
 * lines, narrows the top/bottom). CSS cannot bend glyphs, so `scaleX`/`scaleY`,
 * `perspective`, and `rotateX` give a reasonable hint scaled by the `adj1`
 * intensity. Returns `undefined` for a non-envelope preset.
 *
 * @param preset One of the envelope warp preset names.
 * @param adj1   Optional first adjustment value (raw OOXML units).
 * @param adj2   Optional second adjustment value (raw OOXML units; reserved).
 */
export declare function getEnvelopeCssTransform(preset: string, adj1?: number, adj2?: number): WarpCssTransform | undefined;
/**
 * CSS-transform approximation for a `simple` preset (slant/fade/cascade).
 *
 * These warps are well-modelled by basic 2D transforms (`skewY`, `perspective`,
 * `rotateX`/`rotateY`) scaled by the `adj1` value. Returns `undefined` for a
 * non-simple preset.
 *
 * @param preset One of the simple warp preset names.
 * @param adj1   Optional adjustment value (raw OOXML units).
 */
export declare function getSimpleCssTransform(preset: string, adj1?: number): WarpCssTransform | undefined;
/**
 * Dispatch a preset to its CSS-transform approximation based on its
 * {@link classifyTextWarp} category.
 *
 * Returns the `envelope`/`simple` transform, or `undefined` for `path`/`none`
 * presets (which render via `<textPath>` or flat text respectively). This is
 * the CSS-transform counterpart to {@link buildWarpPath}.
 *
 * @param preset OOXML `prstTxWarp` preset name.
 * @param adj    Optional primary adjustment (raw OOXML 1/60000th units).
 * @param adj2   Optional secondary adjustment (raw OOXML 1/60000th units).
 */
export declare function getWarpCssTransform(preset: PptxTextWarpPreset | string | undefined, adj?: number, adj2?: number): WarpCssTransform | undefined;
//# sourceMappingURL=text-warp.d.ts.map