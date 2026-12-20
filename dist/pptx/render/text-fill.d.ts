/**
 * Gradient / pattern text-fill CSS builder, shared by every binding's text
 * renderer.
 *
 * Pure, framework-agnostic. Returns a neutral CSS record (`Record<string,
 * string | number>`); each binding casts it into its own style type. Uses the
 * `background-clip: text` technique to clip a gradient or repeating-pattern
 * fill to the glyph outlines.
 */
import type { TextStyle } from 'ooxml-core/pptx';
/** A neutral CSS style map (keys are CSS properties; binding-agnostic). */
export type TextCssProperties = Record<string, string | number>;
/**
 * Build CSS properties for gradient, pattern, or picture text fills.
 *
 * Returns `undefined` when the style carries none of `textFillGradient`, a
 * resolvable `textFillPattern`, or a resolved `textFillBlipUrl`.
 */
export declare function buildTextFillCss(style: TextStyle): TextCssProperties | undefined;
//# sourceMappingURL=text-fill.d.ts.map