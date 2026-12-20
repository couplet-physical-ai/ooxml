/**
 * Chart drawing-overlay projector (`c:userShapes`).
 *
 * Projects the parsed {@link PptxChartUserShape} model (resolved by core from
 * the chart's separate `ppt/drawings/drawingN.xml` part) into `SvgPrimitive`
 * descriptors positioned on top of the chart plot. Anchor geometry is
 * chart-relative: `relSizeAnchor` corners are fractions of the chart area,
 * `absSizeAnchor` extents are EMU converted to pixels. Rendered last so the
 * overlay sits above the data marks.
 *
 * A `grpSp` entry (grouped annotation shapes with their own nested
 * transform) is expanded into positioned leaves via core's
 * `flattenChartUserShapes` before projecting, so this module never has to
 * know about groups itself.
 *
 * @module chart-user-shape-overlay
 */
import type { PptxChartData } from 'ooxml-core/pptx';
import type { SvgPrimitive } from './chart-view-model.js';
/** The raw, un-flattened overlay model as parsed/edited (may contain `grpSp` entries). */
type RawUserShape = NonNullable<PptxChartData['userShapes']>[number];
/**
 * Build overlay primitives for all of a chart's user shapes.
 *
 * @param userShapes - Parsed overlay shapes from `chartData.userShapes`.
 * @param svgWidth - View-model SVG width (chart area width in px).
 * @param svgHeight - View-model SVG height (chart area height in px).
 * @returns Overlay primitives, or an empty array when there are none.
 */
export declare function buildChartUserShapeOverlay(userShapes: ReadonlyArray<RawUserShape> | undefined, svgWidth: number, svgHeight: number): SvgPrimitive[];
export {};
//# sourceMappingURL=chart-user-shape-overlay.d.ts.map