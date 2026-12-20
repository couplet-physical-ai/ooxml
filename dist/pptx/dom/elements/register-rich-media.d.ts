import type { ElementRendererRegistry } from '../types.js';
export { renderInkElement } from './ink.js';
export { renderMediaElement } from './media.js';
export { renderOleElement } from './ole.js';
export { renderSmartArtElement } from './smartart.js';
/**
 * Register the rich-media element renderers (`smartArt`, `media`, `ink`,
 * `ole`) on a registry.
 *
 * Kept as a standalone entry point (rather than wiring
 * `createDefaultRegistry()` directly) so the default-registry wiring in
 * `./index.ts` can adopt these renderers in one place without this module
 * needing to touch it; hosts and tests can also call it against their own
 * registries.
 */
export declare function registerRichMediaRenderers(registry: ElementRendererRegistry): void;
//# sourceMappingURL=register-rich-media.d.ts.map