/**
 * `three-view`: the shared host for every three.js scene (3D charts, 3D
 * SmartArt). See `element.ts` for the `<pptx-three-view>` element bindings
 * render, `renderer-host.ts` for the single shared WebGL context, and
 * `types.ts` for the scene-module contract.
 *
 * Nothing reachable from here imports `three` at runtime: scenes receive the
 * module through their mount context, so the main barrel stays free of the
 * optional peer.
 *
 * @module three-view
 */
export { defineThreeViewElement, THREE_VIEW_MARKER_ATTR, THREE_VIEW_TAG } from './element.js';
export { isChart3DViewEnabled, resolveSmartArtThreeViewSpec, smartArtThreeViewSpec, } from './view-spec.js';
export { chartThreeViewSpec, resolveChartThreeViewSpec } from './view-spec-chart.js';
export type { Chart3DFlags } from './view-spec.js';
export { applyChart3DDrag, applyChart3DSelect, handleThreeViewChartEvent, THREE_VIEW_EVENTS, threeViewStateOf, } from './chart-events.js';
export type { Chart3DSelectionBridge, ThreeViewSelectDetail, ThreeViewStateDetail, } from './chart-events.js';
export { settleThreeViews, snapshotThreeViewsIntoClone, THREE_VIEW_SETTLE_TIMEOUT_MS, THREE_VIEW_SNAPSHOT_ATTR, } from './export-snapshot.js';
export type { PptxThreeViewElement } from './element.js';
export { computeThreeViewSize, MAX_DEVICE_PIXEL_RATIO } from './view-size.js';
export { MAX_VIEW_PIXELS } from './renderer-host.js';
export { hasThreeViewOverflow, MAX_THREE_VIEW_OVERFLOW, NO_THREE_VIEW_OVERFLOW, overflowCanvasCss, overflowPixelSize, overflowViewOffset, threeViewOverflowFromNdc, } from './view-overflow.js';
export type { ThreeModule, ThreeViewContext, ThreeViewDragDetail, ThreeViewOverflow, ThreeViewScene, ThreeViewSceneEvent, ThreeViewSceneFactory, ThreeViewSize, ThreeViewSpec, ThreeViewState, } from './types.js';
//# sourceMappingURL=index.d.ts.map