import type { PptxChartAxisFormatting } from 'ooxml-core/pptx';
import type { PlotLayout, ValueRange } from './chart-view-model.js';
/** Resolve where the horizontal category/date axis crosses its linked value axis. */
export declare function horizontalAxisY(valueAxis: PptxChartAxisFormatting | undefined, range: ValueRange, layout: PlotLayout, fallback: 'top' | 'bottom'): number;
/** Resolve where a vertical value axis crosses a category axis. */
export declare function verticalAxisX(categoryAxis: PptxChartAxisFormatting | undefined, categoryCount: number, layout: PlotLayout, fallback: 'left' | 'right', dateValues?: ReadonlyArray<number>): number;
//# sourceMappingURL=chart-axis-crossing.d.ts.map