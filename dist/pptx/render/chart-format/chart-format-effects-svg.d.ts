/**
 * SVG markup for the chart element effects PowerPoint draws (outer shadow,
 * glow, soft edges) and for element boxes (plot area, legend, title, axis
 * label area). The markup becomes a self-contained `data:` SVG image painted
 * through a `<pattern>` def, a def kind every binding already projects, so
 * Gaussian-blurred effects reach all five bindings with no projector change.
 *
 * Geometry is in the chart's own SVG coordinates; sizes in points are scaled
 * with `CHART_PX_PER_PT`, as the chart's fonts are.
 *
 * @module render/chart-format/chart-format-effects-svg
 */
import type { PptxChartElementEffects, PptxChartElementFill, PptxChartElementLine } from 'ooxml-core/pptx';
import type { PaintBox } from './chart-format-paint-svg.js';
/** One shape an effect follows. */
export type EffectShape = {
    kind: 'rect';
    x: number;
    y: number;
    w: number;
    h: number;
    rx?: number;
} | {
    kind: 'path';
    d: string;
    filled: boolean;
    strokeWidth?: number;
} | {
    kind: 'poly';
    points: string;
    closed: boolean;
    filled: boolean;
    strokeWidth?: number;
} | {
    kind: 'circle';
    cx: number;
    cy: number;
    r: number;
};
export declare const ptToPx: (pt: number) => number;
/** Opacity (0..1) of a transparency (0..100). */
export declare const opacityOf: (transparency: number | undefined) => number;
/** A colour safe to put in markup: `#hex` only (model colours are resolved hex). */
export declare function safeColor(color: string | undefined, fallback?: string): string;
interface Paint {
    fill?: string;
    stroke?: string;
    strokeWidth?: number;
}
/** The markup of `shape` painted with `paint`. */
export declare function shapeMarkup(shape: EffectShape, paint: Paint): string;
/** Restart the in-image ids, so the same chart always yields the same markup. */
export declare function resetEffectIds(): void;
/** Effects behind a shape group (shadow, glow), as markup. */
export declare function effectsBehind(shapes: readonly EffectShape[], effects: PptxChartElementEffects | undefined): string;
/** `fill` paint of a shape group, faded at its edges when `softEdge` is set. */
export declare function paintedShapes(shapes: readonly EffectShape[], paint: (shape: EffectShape, index: number) => string, softEdge: number | null | undefined): string;
/** The paint server and opacity of a fill in `box`, or `undefined` when it paints nothing. */
export declare function fillPaintOf(fill: PptxChartElementFill | undefined, box: PaintBox, fallbackFill?: string): {
    defs: string;
    paint: string;
    opacity: number;
} | undefined;
/** The stroke paint of a line over `box` (solid or gradient), or `undefined`. */
export declare function linePaintOf(line: PptxChartElementLine | undefined, box: PaintBox): {
    defs: string;
    paint: string;
    opacity: number;
} | undefined;
/** Stroke widths and offsets (fractions of the width, from the centre line) of a compound line. */
export declare function compoundStrokes(compound: PptxChartElementLine['compound']): Array<[number, number]>;
/**
 * A box (plot area, legend, title, axis label area) with its fill, border
 * and effects. `fallbackFill` is the box's flat-field fill when the format
 * leaves the fill to it.
 */
export declare function boxMarkup(box: {
    x: number;
    y: number;
    w: number;
    h: number;
    rx?: number;
}, fill: PptxChartElementFill | undefined, line: PptxChartElementLine | undefined, effects: PptxChartElementEffects | undefined, fallbackFill?: string): string;
/** A complete SVG document of `width` x `height` (chart coordinates) as a `data:` URL. */
export declare function svgDataUrl(width: number, height: number, body: string): string;
export {};
//# sourceMappingURL=chart-format-effects-svg.d.ts.map