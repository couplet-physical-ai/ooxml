import type { ChartViewModel, LegendEntry } from './chart-view-model-types.js';
/** A 3D scene's own axis labels, in chart px. */
export interface Chart3DBoxLabel {
    text: string;
    x: number;
    y: number;
    anchor: 'start' | 'middle' | 'end';
    fontSize: number;
    /** Defaults to `central` (text centred on `y`). */
    baseline?: 'central' | 'hanging';
}
/**
 * Chrome for a scene that draws its own plot box (the oblique and perspective
 * layouts): its labels replace the flat axes, and the title and legend move
 * to where PowerPoint puts them on a 3D chart.
 */
export interface Chart3DBoxChrome {
    labels: ReadonlyArray<Chart3DBoxLabel>;
    /** List the legend bottom-up (a clustered horizontal bar chart does). */
    reverseLegend: boolean;
    /** Legend entries replacing the flat chart's (a surface lists its value bands). */
    legend?: LegendEntry[];
}
/**
 * Render a `ChartViewModel`'s chrome (everything except data marks) to an
 * `<svg>` sized to `vm.svgWidth` x `vm.svgHeight`, matching the WebGL
 * scene's own world-unit convention (1 world unit = 1 authored chart px) so
 * an element positioned from the same view-model's rects lines up exactly.
 */
export declare function renderChart3DChromeOverlaySvg(doc: Document, source: ChartViewModel, box?: Chart3DBoxChrome): SVGSVGElement;
//# sourceMappingURL=chart-3d-chrome-overlay.d.ts.map