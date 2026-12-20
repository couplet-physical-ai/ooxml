import type { ElementRenderer } from '../types.js';
/**
 * Renderer for `model3d` (embedded GLB/GLTF) elements, vanilla port of Vue's
 * `Model3DRenderer.vue` / React's `Model3DRenderer.tsx`:
 *
 * - Poster image (`posterImage`, then the raster `imageData`) renders by
 *   default; without one, a labelled "3D Model" placeholder box (cube icon)
 *   renders instead, exactly like the other bindings.
 * - When the element carries the model binary (`modelData`), a "view in 3D"
 *   button mounts the shared framework-free vanilla-three controller
 *   (`mountModel3D`, which dynamically imports the OPTIONAL `three` peer
 *   dependency) on demand for interactive rotate/zoom. Vue/React mount the
 *   scene eagerly via their reactive lifecycles; the stateless vanilla
 *   renderer mounts on click so `three` is never touched for passive viewing.
 * - Graceful fallback: when `three` is unavailable or the model fails to load
 *   (`handle.ok === false`), the poster/placeholder stays and the affordance
 *   is removed, mirroring Vue's `showPoster` fallback.
 *
 * The `modelData` data URL becomes a blob (object) URL via core
 * `parseDataUrlToBytes` (never hand-rolled base64), revoked once the mount
 * attempt settles - the same lifecycle as Vue's `useModel3dScene`.
 */
export declare const renderModel3dElement: ElementRenderer;
//# sourceMappingURL=model3d.d.ts.map