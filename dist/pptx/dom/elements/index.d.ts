import type { ElementRendererRegistry } from '../types.js';
export { renderChartElement, renderChartSvgElement } from './chart.js';
export { renderConnectorElement } from './connector.js';
export { renderGroupElement } from './group.js';
export { renderImageElement } from './image.js';
export { renderInkElement } from './ink.js';
export { buildStrokeSvg } from './ink-stroke-svg.js';
export { renderMediaElement } from './media.js';
export { renderOleElement } from './ole.js';
export { renderPlaceholderElement } from './placeholder.js';
export { registerRichMediaRenderers } from './register-rich-media.js';
export { registerExtraRenderers } from './register-extras.js';
export { registerTableChartRenderers } from './register-table-chart.js';
export { renderSmartArtElement, renderSmartArtSvg } from './smartart.js';
export { renderSmartArt3DElement } from './smartart-3d.js';
export { renderTableElement } from './table.js';
export { collectThreeViews, withReusableThreeViews } from './three-view-reuse.js';
export { renderTextBlock } from './text-block.js';
export { renderTextShapeElement } from './text-shape.js';
/**
 * The registry the viewer uses by default.
 *
 * Dedicated renderers: `text`, `shape`, `image`, `picture`, `group`,
 * `connector`, `table`, `chart`, `smartArt`, `media`, `ink`, `ole`,
 * `contentPart`, `zoom`, and `model3d`. Only unknown extension elements fall
 * through to the typed placeholder fallback.
 */
export declare function createDefaultRegistry(): ElementRendererRegistry;
/**
 * {@link createDefaultRegistry} with the chart engine loaded on demand
 * (`renderLazyChartElement`, `../chart-engine.ts`): a page that draws no chart never downloads
 * it. The host prepares the engine before it draws a deck with charts and repaints when it
 * arrives (`loadPptxChartEngine`, `onPptxChartEngine`), as the vanilla viewer does.
 */
export declare function createLazyChartRegistry(): ElementRendererRegistry;
//# sourceMappingURL=index.d.ts.map