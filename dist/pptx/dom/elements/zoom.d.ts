import type { ElementRenderer } from '../types.js';
/**
 * Renderer for `zoom` (Slide Zoom / Section Zoom) elements, vanilla port of
 * Vue's `ZoomRenderer.vue` / React's `ZoomElementRenderer` (static-tile
 * subset):
 *
 * - The element's own preview thumbnail (`imageData`) renders when available;
 *   otherwise a fallback tile shows the target slide number (and the section
 *   id for section zooms), like Vue without a zoom-target lookup provider.
 * - A small "Slide Zoom" / "Section Zoom" badge is drawn in the corner.
 * - `data-zoom-type` / `data-zoom-target` are exposed for hosts and tests.
 * - During presentation, click or keyboard activation navigates to the target.
 * - Fallback thumbnails use target slide metadata when the deck is available.
 */
export declare const renderZoomElement: ElementRenderer;
//# sourceMappingURL=zoom.d.ts.map