/**
 * `animation-color`  -  colour-space interpolation + `p:animClr` keyframe
 * generation for native colour animations. Pure maths, framework-free.
 *
 * @module render/animation-color
 */
import type { PptxColorAnimation } from 'ooxml-core/pptx';
import type { ColorAnimationTarget } from './animation-timeline-types.js';
/** Parse a hex color string (#RRGGBB or RRGGBB) into RGB components (0-255). */
export declare function hexToRgb(hex: string): {
    r: number;
    g: number;
    b: number;
};
/** Convert RGB components (0-255) to a CSS hex color string. */
export declare function rgbToHex(r: number, g: number, b: number): string;
/** Convert RGB (0-255) to HSL (h: 0-360, s: 0-100, l: 0-100). */
export declare function rgbToHsl(r: number, g: number, b: number): {
    h: number;
    s: number;
    l: number;
};
/** Convert HSL (h: 0-360, s: 0-100, l: 0-100) to RGB (0-255). */
export declare function hslToRgb(h: number, s: number, l: number): {
    r: number;
    g: number;
    b: number;
};
/**
 * Interpolate between two hex colors in the specified color space.
 *
 * @param from - Starting hex color
 * @param to - Ending hex color
 * @param t - Interpolation factor (0 = from, 1 = to)
 * @param colorSpace - "rgb" for linear RGB, "hsl" for HSL hue interpolation
 * @param direction - For HSL: "cw" (clockwise) or "ccw" (counter-clockwise) hue rotation
 * @returns Interpolated hex color string
 */
export declare function interpolateColor(from: string, to: string, t: number, colorSpace: 'rgb' | 'hsl', direction?: 'cw' | 'ccw'): string;
/**
 * Resolve the CSS properties to animate from the OOXML attribute name.
 * Falls back to `color` if the attribute is unknown or not provided.
 *
 * Exported so `animation-timeline-absolute`'s `p:tavLst`-driven colour
 * keyframes (a generic `p:anim` node naming a colour attribute, as opposed
 * to the dedicated `p:animClr` behaviour this module was written for) can
 * reuse the exact same attribute-name -> CSS-property mapping instead of
 * duplicating it.
 */
export declare function resolveCssProperties(attrName?: string): string[];
/**
 * Resolve which shape paint targets a `p:animClr` color animation drives, from
 * the same OOXML attribute-name mapping used to emit the keyframes. A `fill`
 * CSS property implies the shape fill; a `stroke` property implies the stroke.
 * Returns an empty array for text/`color`-only animations, which do not need a
 * vector renderer to relinquish its painted fill / stroke.
 */
export declare function resolveColorAnimationTargets(animationOrAttribute?: PptxColorAnimation | string): readonly ColorAnimationTarget[];
/** CSS custom properties that snapshot the shape paint before animation owns it. */
export declare const ANIMATION_COLOR_BASE_PROPERTIES: {
    readonly color: '--pptx-animation-color-base';
    readonly fill: '--pptx-animation-fill-base';
    readonly stroke: '--pptx-animation-stroke-base';
};
/** Sample one authored colour component on its own behaviour clock. */
export declare function timedColorDeclarations(component: PptxColorAnimation, progress: number | undefined, themeColorMap: Readonly<Record<string, string>> | undefined): string;
/**
 * Build CSS `@keyframes` for a color animation (`p:animClr`).
 *
 * Generates keyframe stops at regular intervals with interpolated colors.
 * The CSS property is determined from the `targetAttribute` field which is
 * parsed from `p:attrNameLst` (e.g. "fillcolor" → `backgroundColor`).
 *
 * @param colorAnim - Parsed color animation data
 * @param keyframeName - Name for the generated `@keyframes` rule
 * @param steps - Number of keyframe stops (default 10 for smooth interpolation)
 * @returns CSS `@keyframes` string, or undefined if colors are missing
 */
export declare function buildColorAnimationKeyframes(colorAnim: PptxColorAnimation, keyframeName: string, steps?: number, themeColorMap?: Readonly<Record<string, string>>): string | undefined;
//# sourceMappingURL=animation-color.d.ts.map