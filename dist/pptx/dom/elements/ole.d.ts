import type { ElementRenderer } from '../types.js';
/**
 * Renderer for `ole` (embedded object) elements, vanilla port of Vue's
 * `OleRenderer.vue` (viewer subset):
 *
 * - Preview image (`previewImageData`) with a small type badge overlay when
 *   core decoded one.
 * - Otherwise a type-specific placeholder box (brand colour, icon, display
 *   name + type sublabel) via the shared OLE type-resolution helpers.
 * - When core recovered the embedded payload (`oleEmbeddedData`), an action
 *   bar exposes the same viewer-side affordances as Vue: a Download link, an
 *   Open-in-new-tab button for browser-renderable MIME types (shared
 *   `openUrlInNewTab` handles the data-URL to blob-URL conversion), and a
 *   compact size caption; the full info caption doubles as the tooltip.
 */
export declare const renderOleElement: ElementRenderer;
//# sourceMappingURL=ole.d.ts.map