/**
 * Axis labels for the perspective 3D chart layout (`chart-3d-persp-layout.ts`),
 * placed where PowerPoint puts them (offsets measured on `gt/chart-10,11`):
 *
 * - Value labels: right-aligned 8pt left of the box's front-left edge.
 * - Category labels: centred below the front floor edge, 9pt left and 17pt
 *   down from their point on it.
 * - A horizontal bar box (values along x) swaps the first two: value labels
 *   under the front floor edge, category labels left of the front-left edge.
 * - Series (depth-row) labels: left-aligned off the right floor edge, 9pt right
 *   and 4pt up from their row's centre on it.
 *
 * @module chart-3d-persp-labels
 */
import type { PptxChartAxisFormatting } from 'ooxml-core/pptx';
import type { PerspChartLayout } from './chart-3d-persp-layout.js';
/** One label, in chart px. */
export interface PerspLabel {
    role: 'value' | 'category' | 'series';
    text: string;
    x: number;
    y: number;
    anchor: 'start' | 'middle' | 'end';
    fontSize: number;
}
export interface PerspLabelInput {
    fontSize: number;
    categories: readonly string[];
    /** Depth-row labels; empty when the chart has one row. */
    seriesNames: readonly string[];
    valueAxis: PptxChartAxisFormatting | undefined;
    percent: boolean;
}
type LayoutCore = Pick<PerspChartLayout, 'view' | 'range' | 'categoryX' | 'rows' | 'kind' | 'horizontal'>;
/** Every axis label for a laid-out perspective chart. */
export declare function buildPerspLabels(layout: LayoutCore, input: PerspLabelInput): PerspLabel[];
export {};
//# sourceMappingURL=chart-3d-persp-labels.d.ts.map