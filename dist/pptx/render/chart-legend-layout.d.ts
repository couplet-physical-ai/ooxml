import type { LegendLineSwatch } from './chart-legend-swatch.js';
import type { ChartViewModel } from './chart-view-model.js';
/** One positioned legend entry: swatch origin + colour + label + resolved text style. */
export interface ChartLegendLayoutItem {
    x: number;
    y: number;
    color: string;
    label: string;
    /** Label font size in slide-px, already crossed the pt -> px boundary (see chart-font.ts). */
    fontSize: number;
    /** Label text colour; `c:legendEntry/c:txPr` colour when set, else the default slate. */
    fill: string;
    fontWeight: 'normal' | 'bold';
    fontStyle: 'normal' | 'italic';
    fontFamily?: string;
    /** Present for a line-drawn series: draw a line + marker sample instead of the rect swatch. */
    lineSwatch?: LegendLineSwatch;
}
/**
 * Compute the positioned legend entries for a chart view model.
 *
 * @param vm - The chart view model (`vm.legend` / `vm.legendX` / `vm.legendY`
 *   / `vm.legendAnchor`, as produced by `buildChartViewModel`). Each entry may
 *   carry a `textStyle` applied by `applyLegendEntryOverrides` from that
 *   entry's `c:legendEntry/c:txPr` override.
 */
/** Looks a dictionary key up; returns the key itself on a miss (every binding's translator does). */
export type LegendLabelTranslate = (key: string) => string;
export declare function computeChartLegendLayout(vm: ChartViewModel, translate?: LegendLabelTranslate): ChartLegendLayoutItem[];
//# sourceMappingURL=chart-legend-layout.d.ts.map