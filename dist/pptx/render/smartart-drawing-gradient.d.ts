/**
 * SVG gradient paint servers for cached SmartArt drawing shapes (`a:gradFill`).
 * Split out of `smartart-drawing.ts`.
 *
 * @module render/smartart-drawing-gradient
 */
import type { PptxSmartArtDrawingShape } from 'ooxml-core/pptx';
/** One stop of a cached shape's gradient fill, ready to place as an SVG `<stop>`. */
export interface RenderedGradientStop {
    /** Percentage offset, e.g. `"37%"`. */
    offset: string;
    color: string;
    opacity?: number;
}
/**
 * A gradient paint server for a cached shape, in SVG terms.
 *
 * The OOXML angle is already converted to the axis endpoints here, because a
 * gradient is not expressible as a plain `fill` string: the binding has to emit
 * a `<defs>` entry and reference it. Keeping the geometry on this side means the
 * conversion happens once instead of once per binding.
 */
export interface RenderedGradient {
    /** Element id to emit and reference; unique within the diagram. */
    id: string;
    kind: 'linear' | 'radial';
    /** Axis endpoints as percentages (`kind === 'linear'`). */
    x1?: string;
    y1?: string;
    x2?: string;
    y2?: string;
    /** Centre and radius as percentages (`kind === 'radial'`). */
    cx?: string;
    cy?: string;
    r?: string;
    stops: RenderedGradientStop[];
}
/**
 * Build the SVG gradient for a cached shape's `a:gradFill`, or `undefined` when
 * it has none.
 *
 * The OOXML angle is clockwise from +x with y pointing down, which is also the
 * SVG convention, so sin/cos map straight onto the axis endpoints.
 */
export declare function resolveDrawingShapeGradient(shape: PptxSmartArtDrawingShape, id: string): RenderedGradient | undefined;
//# sourceMappingURL=smartart-drawing-gradient.d.ts.map