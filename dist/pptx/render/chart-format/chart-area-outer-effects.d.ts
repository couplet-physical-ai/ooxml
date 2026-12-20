/**
 * The chart area's outer shadow and glow, which PowerPoint draws OUTSIDE the
 * chart frame (the chart area is the whole frame, so an effect drawn inside
 * the chart's own SVG would be clipped at its edges).
 *
 * They are expressed as the element-level effect style every binding already
 * applies to an element's container (`getComputedEffectStyle` turns it into a
 * `box-shadow` and a glow `drop-shadow` filter), so all five bindings draw
 * them with no binding change.
 *
 * @module render/chart-format/chart-area-outer-effects
 */
import type { PptxChartData, ShapeStyle } from 'ooxml-core/pptx';
/**
 * The effect style of a chart's frame from its chart-area format, or
 * `undefined` when the chart area casts nothing. A chart area with no fill
 * and no border has no shape to cast from, so it casts nothing either.
 */
export declare function chartAreaEffectStyle(data: PptxChartData | undefined): ShapeStyle | undefined;
//# sourceMappingURL=chart-area-outer-effects.d.ts.map