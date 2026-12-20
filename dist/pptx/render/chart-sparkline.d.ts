export interface SparklineData {
    values: number[];
    type: 'line' | 'bar' | 'winLoss';
    color?: string;
    negativeColor?: string;
    width?: number;
    height?: number;
}
/**
 * Render a sparkline as an SVG string.
 *
 * - **Line**: SVG `<polyline>` connecting data points.
 * - **Bar**: SVG `<rect>` bars for each value, negative bars extend downward.
 * - **Win/Loss**: Fixed-height bars  -  up for positive, down for negative/zero.
 */
export declare function renderSparklineSvg(data: SparklineData): string;
//# sourceMappingURL=chart-sparkline.d.ts.map