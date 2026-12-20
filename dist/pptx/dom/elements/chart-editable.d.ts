import type { PptxChartData, PptxElement } from 'ooxml-core/pptx';
import type { ElementRenderContext } from '../types.js';
import { CHART_FORMAT_REQUEST_EVENT } from './chart-format-request.js';
export { CHART_FORMAT_REQUEST_EVENT };
export type { ChartFormatRequestEvent } from './chart-format-request.js';
/**
 * chart-editable: direct on-canvas chart editing for the vanilla binding, the
 * counterpart of `smartart-editable.ts` and the port of Vue's
 * `useChartCanvasInteraction`.
 *
 * The drag state machine, the hit-target stylesheet and the selected-mark
 * highlight all live in `pptx-viewer-shared/render/chart-canvas-drag`; this
 * module is only the DOM listener plumbing, so a change to the drag maths
 * reaches all five bindings at once.
 *
 * Press a bar / dot / slice to select it, drag it vertically to change its
 * value (live local preview, committed ONCE on release so one drag is one undo
 * step), Escape cancels. The projector always emits the `data-chart-*`
 * attributes but they stay pointer-transparent until the container carries
 * `pptx-chart-interactive`, which is what keeps thumbnails and the show stage
 * inert.
 *
 * A press also reports the part through `context.onChartPartSelect`, which
 * the app stores and threads back down as `context.chartPartSelection`. That
 * round trip is what lets the chart inspector (`chart-data-grid.ts` /
 * `chart-point-index.ts`) ring-highlight and scroll to the matching row, the
 * vanilla counterpart of Vue's `chart-part-selection` provide/inject bridge.
 */
export declare function attachChartEditing(container: HTMLElement, element: PptxElement, context: ElementRenderContext, 
/** Re-project the chart into `container` from the given (preview) data. */
repaint: (chartData: PptxChartData) => void): void;
//# sourceMappingURL=chart-editable.d.ts.map