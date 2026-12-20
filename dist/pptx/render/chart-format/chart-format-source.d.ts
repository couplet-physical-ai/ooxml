/**
 * PowerPoint's source for the shared chart Format pane: what a
 * `PptxChartData` reads as (`ChartFormatSource` of `src/ui/src/chart`). The
 * element view is the core's `readChartElementFormat`, so the pane keeps every
 * PowerPoint section (pattern and picture fills, effects, 3-D Format, Text
 * Options, the secondary axis) as extension sections the neutral source lacks.
 * Series of the 2-D, unstacked families also get the shared Trendlines and
 * Error Bars sections (several trendlines; amount, direction, end caps and
 * custom values).
 *
 * @module render/chart-format/chart-format-source
 */
import type { PptxChartData } from 'ooxml-core/pptx';
import type { ChartFormatSource } from '../../../chart/format-pane-view.js';
/** The Format pane source of `data`. */
export declare function pptxChartFormatSource(data: PptxChartData): ChartFormatSource;
//# sourceMappingURL=chart-format-source.d.ts.map