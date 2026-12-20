import { type ChartGradientFill } from 'ooxml-core/chart';
import type { ChartFillPart } from 'ooxml-core/xlsx';
/** Preview a gesture in the rendered SVG; the workbook is edited once on release. */
export declare function createChartGradientPreview(root: ShadowRoot, drawing: number, series: number | ChartFillPart, gradient: ChartGradientFill): {
    paint: (fill: ChartGradientFill) => void;
    position(index: number, position: number): void;
    restore(): void;
};
