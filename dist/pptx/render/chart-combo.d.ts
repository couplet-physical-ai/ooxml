import type { PptxChartData, PptxElement } from 'ooxml-core/pptx';
import type { ChartViewModel } from './chart-view-model.js';
/** Build a bar + line combo chart, including independently scaled secondary series. */
export declare function buildComboViewModel(element: PptxElement, chartData: PptxChartData, categoryLabels: ReadonlyArray<string>): ChartViewModel;
//# sourceMappingURL=chart-combo.d.ts.map