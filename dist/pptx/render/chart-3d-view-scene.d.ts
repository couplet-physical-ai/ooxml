/**
 * `<pptx-three-view>` scene module for 3D charts.
 *
 * Mounts a chart spec by its geometry: a 3-D Pie on its fitted camera
 * (`chart-3d-pie-scene.ts`), the line / area / surface box and a bar3D chart
 * without right-angle axes on the perspective box (`chart-3d-persp-scene.ts`),
 * and the right-angle-axes `bar3D` (`c:view3D/@rAngAx=1`, its own default;
 * verified against `gt/chart-01.webp`) here. A chart with nothing to draw has
 * no spec at all, so its 2D chart stays.
 *
 * The oblique projection is built as a plain `OrthographicCamera` (1 world
 * unit = 1 authored chart px, matching `chart-3d-chrome-overlay.ts`'s
 * overlay `<svg>` viewBox exactly) with a SHEAR term hand-inserted into its
 * projection matrix, rather than tilting the camera or shearing the scene
 * graph: only the camera carries the projection, which keeps every box's world
 * position/size meaningful on its own instead of encoding the illusion into
 * mesh transforms.
 *
 * @module chart-3d-view-scene
 */
import type * as THREE from 'three';
import type { ThreeViewContext, ThreeViewScene } from '../three-view/types.js';
import type { Chart3DSpec } from './chart-3d-spec.js';
/**
 * The oblique chart camera. Camera distance is chosen so `NEAR`/`FAR` stay
 * tight around the scene's own (tiny) depth extent. Exported for tests.
 */
export declare function buildObliqueCamera(three: ThreeModule, svgWidth: number, svgHeight: number, shearX: number, shearY: number): THREE.OrthographicCamera;
type ThreeModule = typeof THREE;
export declare function mountChart3DView(spec: Chart3DSpec, ctx: ThreeViewContext): Promise<ThreeViewScene>;
export {};
//# sourceMappingURL=chart-3d-view-scene.d.ts.map