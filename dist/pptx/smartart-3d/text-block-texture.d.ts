/**
 * Canvas texture for a `SmartArt3DTextBlock`, for the `<pptx-three-view>`
 * SmartArt scene (`view-scene.ts`).
 *
 * Unlike the legacy `smartart-3d/text-texture.ts` (which imports `three`
 * statically and re-wraps text itself), this draws the ALREADY wrapped/
 * positioned lines a `SmartArt3DTextBlock` carries (built from the same 2D
 * projection the SVG renderer uses), and takes the runtime `three` module as
 * a parameter so it stays out of the tsup-bundled `dist/index.mjs` (see the
 * "no runtime `three` import" rule in `three-view/types.ts`).
 *
 * @module smartart-3d/text-block-texture
 */
import type * as THREE from 'three';
import type { SmartArt3DTextBlock } from '../render/smartart-3d-types.js';
import type { ThreeModule } from '../three-view/types.js';
/** A built label texture plus the world-space plane size it should fill. */
export interface TextBlockTexture {
    texture: THREE.CanvasTexture;
    worldWidth: number;
    worldHeight: number;
}
/** Build a canvas texture rendering `block`'s pre-wrapped lines, or `null` off-DOM. */
export declare function buildTextBlockTexture(three: ThreeModule, block: SmartArt3DTextBlock): TextBlockTexture | null;
//# sourceMappingURL=text-block-texture.d.ts.map