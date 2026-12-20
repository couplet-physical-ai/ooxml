/**
 * SVG paint servers for the chart element fills and lines the flat chart
 * fields cannot carry (gradient, pattern and picture), as markup for the
 * self-contained effect images of `chart-format-effects-svg.ts`.
 *
 * Gradients come from the shared chart gradient painter
 * (`buildChartGradientDef`), patterns from the shared preset tiles
 * (`getPatternTile`), so a chart element paints exactly like a chart series
 * or a shape with the same fill.
 *
 * @module render/chart-format/chart-format-paint-svg
 */
import type { PptxChartGradientFill, PptxChartPatternFill } from 'ooxml-core/pptx';
/** A box in chart SVG coordinates. */
export interface PaintBox {
    x: number;
    y: number;
    w: number;
    h: number;
}
/** A paint: `defs` to put in the image and the `fill` / `stroke` value that uses them. */
export interface PaintServer {
    defs: string;
    paint: string;
}
/** Restart paint ids (each effect image is its own document). */
export declare function resetPaintIds(): void;
/**
 * A gradient paint server over `box`. Linear gradients are laid out in user
 * space on the box, so a horizontal or vertical line (a box with no height
 * or width) still shows its colours.
 */
export declare function gradientPaint(gradient: PptxChartGradientFill, box: PaintBox): PaintServer;
/** A preset pattern (`a:pattFill`) paint server, or `undefined` for an unknown preset. */
export declare function patternPaint(pattern: PptxChartPatternFill): PaintServer | undefined;
/** A picture paint server: stretched over `box`, or tiled. */
export declare function picturePaint(src: string, box: PaintBox, tile: boolean): PaintServer;
//# sourceMappingURL=chart-format-paint-svg.d.ts.map