import type { ElementRendererRegistry } from '../types.js';
export { renderContentPartElement } from './contentpart.js';
export { renderModel3dElement } from './model3d.js';
export { renderZoomElement } from './zoom.js';
/**
 * Register the remaining "extra" element renderers (`model3d`, `zoom`,
 * `contentPart`) on a registry. The `unknown` type intentionally stays on the
 * fallback placeholder.
 *
 * Kept as a standalone entry point (like `registerRichMediaRenderers`) so the
 * default-registry wiring in `./index.ts` can adopt these renderers in one
 * place; hosts and tests can also call it against their own registries.
 */
export declare function registerExtraRenderers(registry: ElementRendererRegistry): void;
//# sourceMappingURL=register-extras.d.ts.map