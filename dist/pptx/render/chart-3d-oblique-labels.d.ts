/**
 * Axis labels for the right-angle-axes 3D bar chart
 * (`chart-3d-oblique-layout.ts`), placed where PowerPoint puts them: off the
 * FRONT edges of the box, not off the back wall.
 *
 * - Value labels: along the front edge of the wall that carries the value
 *   gridlines (left edge for columns, bottom edge for a horizontal chart).
 * - Category labels: centred on each category along the other front edge.
 * - `standard` grouping: one series label per depth row, off the right end of
 *   the floor (columns only; PowerPoint's horizontal standard bar has no row
 *   axis labels in its default layout).
 *
 * @module chart-3d-oblique-labels
 */
import type { ObliqueChartLayout } from './chart-3d-oblique-layout.js';
/** Gap between a value label and the box edge it labels. */
export declare const OBLIQUE_VALUE_LABEL_GAP: number;
/** Gap between a category or series label and the box edge it labels. */
export declare const OBLIQUE_CATEGORY_LABEL_GAP: number;
/** One label, in chart px. */
export interface ObliqueLabel {
    role: 'value' | 'category' | 'series';
    text: string;
    x: number;
    y: number;
    anchor: 'start' | 'middle' | 'end';
    /** `central` centres the text on `y`. */
    baseline: 'central' | 'hanging';
    fontSize: number;
}
export interface ObliqueLabelInput {
    fontSize: number;
    categories: readonly string[];
    seriesNames: readonly string[];
    valueText: (value: number) => string;
}
type LayoutCore = Pick<ObliqueChartLayout, 'horizontal' | 'grouping' | 'origin' | 'shear' | 'box' | 'range' | 'valueScale'>;
/** Every axis label for a laid-out oblique bar chart. */
export declare function buildObliqueLabels(layout: LayoutCore, input: ObliqueLabelInput): ObliqueLabel[];
export {};
//# sourceMappingURL=chart-3d-oblique-labels.d.ts.map