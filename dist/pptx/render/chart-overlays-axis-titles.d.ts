/**
 * chart-overlays-axis-titles.ts: `computeAxisTitlePrimitives`, building
 * `SvgText[]` for the X and Y axis titles. Split out of chart-overlays.ts to
 * keep that module under the repo's file-size guideline.
 *
 * Ported / adapted from:
 *   packages/react/src/viewer/utils/chart-chrome.tsx (axis titles)
 *
 * @module chart-overlays-axis-titles
 */
import type { PptxChartData } from 'ooxml-core/pptx';
import type { PlotLayout, SvgText } from './chart-view-model.js';
/**
 * Build `SvgText[]` for the X and Y axis titles.
 *
 * Axis titles are read from `chartData.axes`:
 *   - the primary category axis (`catAx`, `axPos === 'b'`) drives the X title
 *   - the primary value axis (`valAx`, `axPos === 'l'` or first `valAx`) drives the Y title
 *
 * **Rotation note**: `SvgText` has no `transform` or `rotate` field.  The Y
 * axis title is therefore placed to the left of the plot without rotation and
 * noted inline.  If the orchestrator adds a `transform?: string` field to
 * `SvgText` (or a new `SvgTransform` wrapper primitive), the Y title can be
 * rendered rotated -90 degrees by passing
 * `transform: \`rotate(-90, ${x}, ${y})\`` (the template expression is
 * straightforward once the field exists).
 *
 * @param chartData  Full parsed chart data.
 * @param layout     Plot-area bounding box.
 */
export declare function computeAxisTitlePrimitives(chartData: PptxChartData, layout: PlotLayout): SvgText[];
//# sourceMappingURL=chart-overlays-axis-titles.d.ts.map