/**
 * The DOM renderer's chart engine (the chart view model, its SVG projection, on-canvas chart
 * editing and the 3D chart scene), loaded when a deck has a chart or a chart is drawn.
 *
 * Element renderers are synchronous, so a viewer prepares the engine before it draws a deck that
 * has charts ({@link loadPptxChartEngine}, {@link hasPptxCharts}). A chart drawn before the engine
 * is in (a chart inserted, pasted or received from a collaborator) gets its positioned frame,
 * starts the load, and the viewer repaints when the engine arrives ({@link onPptxChartEngine}).
 * The state lives on `globalThis` so every published entry of `ooxml-ui/pptx` sees one engine.
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { ElementRenderer } from './types.js';
/** What the engine module exports. */
export type PptxChartEngine = typeof import('./chart-engine-entry.js');
/** The chart engine when it has loaded, else `undefined`. */
export declare function pptxChartEngine(): PptxChartEngine | undefined;
/**
 * Load the chart engine (once). Listeners registered with {@link onPptxChartEngine} run when it
 * arrives. A failed load is retried by the next call.
 */
export declare function loadPptxChartEngine(): Promise<PptxChartEngine>;
/** Calls `listener` when the engine loads (not when it has already). Returns the removal. */
export declare function onPptxChartEngine(listener: (engine: PptxChartEngine) => void): () => void;
/** Whether any of `elements` (groups included) is a chart. */
export declare function hasPptxCharts(elements: Iterable<PptxElement> | undefined): boolean;
/**
 * Whether a deck's slides (and the layout and master elements drawn with them) have a chart.
 */
export declare function deckHasPptxCharts(slides: Iterable<{
    elements?: PptxElement[] | undefined;
}>, templates?: Iterable<readonly PptxElement[] | undefined>): boolean;
/**
 * The `chart` renderer that draws through the engine once it has loaded. Before then it draws
 * the chart's positioned frame and starts the load; the viewer repaints when it arrives.
 */
export declare const renderLazyChartElement: ElementRenderer;
//# sourceMappingURL=chart-engine.d.ts.map