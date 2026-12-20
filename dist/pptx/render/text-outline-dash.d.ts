/**
 * Dashed text outline (`a:rPr > a:ln > a:prstDash`) as CSS.
 *
 * `-webkit-text-stroke` can only paint a solid stroke, so a dashed outline
 * (COM-verified: `audit-text` slide 13's "DASH OUTLINE" run, which PowerPoint
 * draws as broken black dashes around a yellow fill) used to render solid.
 * The stroke is instead made transparent and a repeating diagonal stripe of
 * the outline colour is painted underneath it, clipped to the glyphs with
 * `background-clip: text`. Only the stroke band shows the stripes (the fill
 * is painted over the rest via `-webkit-text-fill-color`), so the outline
 * reads as a run of dashes whose lengths follow the preset's ECMA-376 dash
 * pattern in multiples of the line width. The stripes run diagonally, so
 * horizontal and vertical strokes both break up, which is the closest a
 * box-level paint can get to dashes that follow each glyph contour.
 *
 * Pure and framework-agnostic: returns a neutral CSS record, merged by
 * `text-run-style.ts` for every binding.
 *
 * @module text-outline-dash
 */
import type { TextStyle } from 'ooxml-core/pptx';
/** The CSS a dashed text outline merges onto its run. */
export interface TextOutlineDashCss {
    WebkitTextStroke: string;
    WebkitTextFillColor: string;
    background: string;
    backgroundClip: string;
    WebkitBackgroundClip: string;
}
/**
 * Resolve a run's dashed outline to CSS, or `undefined` when the run has no
 * outline, a solid/unknown dash, or already owns the `background` for a
 * gradient, pattern or picture text fill (or a highlight) that the stripes
 * would clobber; such runs keep the plain solid stroke.
 *
 * @param s         The run style.
 * @param fillColor The colour the run's glyphs are filled with.
 */
export declare function resolveTextOutlineDashCss(s: Pick<TextStyle, 'textOutlineWidth' | 'textOutlineColor' | 'textOutlineDash' | 'textFillGradient' | 'textFillPattern' | 'textFillBlipUrl' | 'highlightColor' | 'textFillNone'>, fillColor: string | undefined): TextOutlineDashCss | undefined;
//# sourceMappingURL=text-outline-dash.d.ts.map