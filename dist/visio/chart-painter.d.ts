import type { renderChartSvg } from 'ooxml-core/chart';
import type { VisioDocument } from 'ooxml-core/visio';
type Painter = typeof renderChartSvg;
/** Loads the chart painter once; resolves when charts draw synchronously. */
export declare function loadVisioChartPainter(): Promise<void>;
/** The chart painter once it has loaded, else undefined (and the load is started). */
export declare function visioChartPainter(): Painter | undefined;
/** Whether charts draw now (the painter has loaded). */
export declare const visioChartPainterReady: () => boolean;
/**
 * Calls `listener` once the painter has loaded (charts drawn as frames until then can repaint);
 * nothing when it already has. The returned function stops listening.
 */
export declare function onVisioChartPainter(listener: () => void): () => void;
/** Whether any page of `document` has an embedded chart. */
export declare const hasVisioCharts: (document: VisioDocument) => boolean;
/**
 * Loads the chart painter when `document` holds a chart, so its pages draw the charts at once; a
 * drawing without one loads nothing and gets undefined. Hosts that call `renderPage` themselves
 * wait for this first.
 */
export declare function prepareVisioCharts(document: VisioDocument): Promise<void> | undefined;
export {};
