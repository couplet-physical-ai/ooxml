/**
 * layout-preview.ts: geometry for the New Slide / Layout gallery thumbnails.
 *
 * A thumbnail draws the layout's real artwork at slide scale inside a small
 * box, which every binding does the same way: size an inner surface to the
 * slide's own pixel dimensions, paint the layout's background on it, scale it
 * down with a transform, and outline the placeholder frames on top. The
 * background and the outlines are the subtle steps, so they live here rather
 * than five times over.
 *
 * The functions are pure and framework-neutral: they return numbers and a
 * descriptor, and the binding maps that onto its own style object.
 *
 * @module render/layout-preview
 */
import type { PptxSlide } from 'ooxml-core/pptx';
import type { CssStyleMap } from './element-style-transform.js';
/** A layout's resolved background, in the fields a slide carries it in. */
export type LayoutPreviewBackground = Pick<PptxSlide, 'backgroundColor' | 'backgroundImage' | 'backgroundImageProperties' | 'backgroundGradient' | 'backgroundPattern'>;
/** A layout as far as a thumbnail is concerned. */
export interface LayoutPreviewSource extends LayoutPreviewBackground {
    /** Slide width in CSS pixels. */
    width?: number;
    /** Slide height in CSS pixels. */
    height?: number;
    placeholders?: readonly LayoutPreviewPlaceholder[];
}
/** A placeholder slot, as reported by the core layout preview. */
export interface LayoutPreviewPlaceholder {
    type: string;
    idx?: string;
    x?: number;
    y?: number;
    width?: number;
    height?: number;
}
/** One placeholder outline, already positioned in unscaled slide space. */
export interface LayoutPreviewFrame {
    /** Stable key for list rendering. */
    key: string;
    type: string;
    left: number;
    top: number;
    width: number;
    height: number;
}
/** Everything a binding needs to render one thumbnail. */
export interface LayoutPreviewGeometry {
    /** Outer box, in CSS pixels. */
    boxWidth: number;
    boxHeight: number;
    /** Inner surface size, in unscaled slide pixels. */
    surfaceWidth: number;
    surfaceHeight: number;
    /** Factor to apply as `transform: scale(...)` on the inner surface. */
    scale: number;
    backgroundColor: string;
    /**
     * The layout's background fields, with {@link backgroundColor} filled in.
     * Spread onto the stand-in slide a slide stage draws the artwork from, so
     * the stage paints the layout's picture, gradient or pattern as it paints
     * a slide's.
     */
    slideBackground: LayoutPreviewBackground;
    /**
     * The same background as CSS, for a surface drawn without a slide stage:
     * what `getSlideBackgroundStyle` paints a slide with, including the
     * `--pptx-slide-bg-*` custom properties a background-filled shape reads.
     */
    background: CssStyleMap;
    /**
     * Border width for placeholder outlines, pre-divided by {@link scale}.
     *
     * The outlines live inside the scaled surface, so a plain 1.5px border
     * would be multiplied down to a hairline that vanishes at thumbnail size.
     * Dividing here keeps the drawn width constant on screen whatever the
     * slide dimensions are.
     */
    frameBorderWidth: number;
    frames: LayoutPreviewFrame[];
}
/**
 * Compute the geometry for one layout thumbnail.
 *
 * @param layout - The layout preview from `getLayoutPreview`, or any object
 *   carrying the same dimensions and placeholder frames.
 * @param boxWidth - Thumbnail width in CSS pixels.
 * @param boxHeight - Thumbnail height in CSS pixels.
 * @returns A descriptor the binding maps onto its own styles.
 *
 * @example
 * ```ts
 * const geometry = buildLayoutPreviewGeometry({ width: 960, height: 540 }, 128, 72);
 * // => geometry.scale === 0.1333...
 * ```
 */
export declare function buildLayoutPreviewGeometry(layout: LayoutPreviewSource | undefined, boxWidth: number, boxHeight: number): LayoutPreviewGeometry;
/**
 * Turn placeholder slots into drawable outlines.
 *
 * Slots without a full frame are skipped: a placeholder that inherits its
 * position from the master reports no geometry at all, and defaulting the
 * missing values to zero would stack empty boxes in the top-left corner.
 */
export declare function buildLayoutPreviewFrames(placeholders: readonly LayoutPreviewPlaceholder[] | undefined): LayoutPreviewFrame[];
//# sourceMappingURL=layout-preview.d.ts.map