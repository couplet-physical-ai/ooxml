/**
 * Pure-DOM projector for the framework-agnostic chart view-model engine.
 *
 * `buildChartViewModel` projects a chart element into a `ChartViewModel` of
 * pure `SvgPrimitive` descriptors; this module maps that descriptor list to
 * real SVG DOM (no framework), mirroring Vue's `ChartViewModelSvg.vue` and
 * React's `renderChartViewModel`. The vanilla binding renders its charts with
 * it, and the 3D chart scene draws its SVG chrome overlay (title, legend,
 * axis labels) with the same code so 2D and 3D text match exactly.
 *
 * Moved here from `packages/vanilla/src/viewer/render/elements/chart-svg.ts`.
 *
 * @module chart-view-model-dom
 */
import { type LegendLabelTranslate } from './chart-legend-layout.js';
import type { ChartViewModel, SvgLine, SvgPrimitive, SvgText } from './chart-view-model.js';
/** Render a full `ChartViewModel` to an `<svg>` element. */
export declare function renderChartViewModelSvg(doc: Document, vm: ChartViewModel, preserveAspectRatio: 'none' | 'xMidYMid meet', translate?: LegendLabelTranslate): SVGSVGElement;
/** One `SvgPrimitive` descriptor to its SVG node (`null` for non-visual kinds). */
export declare function renderChartPrimitiveSvg(doc: Document, prim: SvgPrimitive): SVGElement | null;
export declare function renderChartLineSvg(doc: Document, line: SvgLine): SVGLineElement;
export declare function renderChartTextSvg(doc: Document, text: SvgText): SVGTextElement;
/** Legend swatches + labels (horizontal row, or a vertical stack on the side). */
export declare function appendChartLegendSvg(doc: Document, svg: SVGElement, vm: ChartViewModel, translate?: LegendLabelTranslate): void;
//# sourceMappingURL=chart-view-model-dom.d.ts.map