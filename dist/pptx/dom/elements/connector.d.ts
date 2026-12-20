import type { ElementRenderer } from '../types.js';
/**
 * Renderer for `connector` elements: straight, bent, and curved connectors as
 * an inline SVG spanning the element's bounding box, with stroke
 * colour/width/dash, start/end arrowheads, and compound (double/triple) line
 * support, text labels, and line-level shadow/glow effects. Vanilla port of
 * Vue's `ConnectorRenderer.vue` and React's connector effects path.
 *
 * Flip is baked into the geometry (not a CSS transform) so arrowheads point
 * the right way; only rotation goes on the wrapper transform.
 */
export declare const renderConnectorElement: ElementRenderer;
//# sourceMappingURL=connector.d.ts.map