import type { ElementRenderer } from '../types.js';
/**
 * Renderer for `ink` elements, vanilla port of Vue's `InkRenderer.vue`
 * (viewer subset):
 *
 * Freehand ink strokes (`inkPaths`) render as inline SVG `<path>`s inside the
 * element's bounding box, with per-stroke colour / width / opacity resolved
 * from the parallel `inkColors` / `inkWidths` / `inkOpacities` arrays.
 *
 * Pressure-sensitive variable-width strokes render when the element carries
 * per-point pressure data (`inkPointPressures`), or a legacy per-point
 * `inkWidths` array with variation: each sampled point becomes a `<circle>`
 * whose radius follows the interpolated width (shared
 * `generatePressureCircles` maths). Tilt-aware calligraphic nib strokes render
 * when a path carries genuine `inkPointTiltX`/`inkPointTiltY` lean, taking
 * priority over pressure circles (shared `buildInkGroupStrokes` decision
 * function, the same one `contentpart.ts` uses for a loaded `p:contentPart`).
 * Strokes without either degrade to plain constant-width paths.
 *
 * Presentation mode progressively replays constant-width paths using the
 * shared dash-offset timing model. Highlighter strokes use multiply blending.
 * Pressure circles and nib marks remain static because SVG dash replay only
 * applies to paths.
 */
export declare const renderInkElement: ElementRenderer;
//# sourceMappingURL=ink.d.ts.map