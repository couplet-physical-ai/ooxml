import type { PptxChartAxisFormatting } from 'ooxml-core/pptx';
import type { PlotLayout, SvgText } from './chart-view-model.js';
/** Build leaf and grouped parent category labels in separate axis bands. */
export declare function buildMultiLevelCategoryLabels(categoryLabels: ReadonlyArray<string>, categoryLevels: ReadonlyArray<ReadonlyArray<string>> | undefined, sourceIndices: ReadonlyArray<number>, layout: PlotLayout, spacing: 'bar' | 'line', axis: PptxChartAxisFormatting | undefined, labelY: number, labelsAbove: boolean, offset: number): SvgText[];
//# sourceMappingURL=chart-category-labels.d.ts.map