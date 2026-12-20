/** The (series, category) a raycast hit landed on, plus its authored value. */
export interface BarChart3DHit {
    seriesIndex: number;
    categoryIndex: number;
    value: number;
}
/** The subset of {@link BarChart3DSceneOptions} the hover tooltip needs. */
export interface BarChart3DHoverTooltipData {
    categoryLabels: ReadonlyArray<string>;
    seriesNames: ReadonlyArray<string>;
    numberFormats?: ReadonlyArray<string | undefined>;
}
/**
 * Build the hover-tooltip text for a raycast hit on a bar3D box mesh, or
 * `undefined` when there is no hit.
 *
 * Mirrors `buildMarkTooltip`'s "<series>, <category>: <value>" text exactly,
 * so a bar3D box's tooltip reads identically to the flat SVG bar renderer's.
 */
export declare function buildBarChart3DHoverTooltip(hit: BarChart3DHit | null | undefined, data: BarChart3DHoverTooltipData): string | undefined;
//# sourceMappingURL=bar-chart-3d-hit-test.d.ts.map