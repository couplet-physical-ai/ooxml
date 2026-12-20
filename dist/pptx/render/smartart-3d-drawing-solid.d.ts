/**
 * The lit (bevel / scene quick style) half of the cached-drawing SmartArt 3D
 * model: per-shape solids and gradients, plus the diagram's light rig and
 * camera (framework-agnostic, pure).
 *
 * `smartart-3d-drawing-model.ts` builds the flat meshes; this module decorates
 * them when {@link resolveSmartArt3DStylePath} picks `'bevel'` or `'scene'`.
 *
 * @module render/smartart-3d-drawing-solid
 */
import type { PptxSmartArtData, PptxSmartArtDrawingShape } from 'ooxml-core/pptx';
import type { SmartArt3DCamera, SmartArt3DGradient, SmartArt3DLighting } from './smartart-3d-solid-types.js';
import type { Point2, SmartArt3DMesh, SmartArt3DStyleCategory } from './smartart-3d-types.js';
import type { Rgb } from './smartart-3d-vertex-shading.js';
import type { RenderedShape } from './smartart-drawing.js';
/**
 * The shape's gradient in mesh-local space, or `undefined` for a plain fill.
 *
 * @param toLocal - maps a viewBox point (y-down, before the shape's own
 *   rotation / flip) to mesh-local space (y-up, rotation applied).
 */
export declare function buildSmartArt3DGradient(rendered: RenderedShape, toLocal: (p: Point2) => Point2): SmartArt3DGradient | undefined;
/** Where a mesh-local point falls along a gradient, 0..1. */
export declare function smartArt3DGradientCoordinate(p: Point2, gradient: SmartArt3DGradient): number;
/** The sRGB colour a gradient paints at a mesh-local point (stops interpolated in sRGB, as SVG does). */
export declare function smartArt3DGradientColor(gradient: SmartArt3DGradient, p: Point2): Rgb;
/** Give a flat mesh its lit solid and gradient, from its cached shape. */
export declare function decorateSmartArt3DMesh(mesh: SmartArt3DMesh, shape: PptxSmartArtDrawingShape, rendered: RenderedShape, toLocal: (p: Point2) => Point2): void;
/** The light rig and camera for a lit diagram. */
export declare function resolveSmartArt3DSceneSetup(data: PptxSmartArtData, category: SmartArt3DStyleCategory): {
    lighting?: SmartArt3DLighting;
    camera?: SmartArt3DCamera;
};
//# sourceMappingURL=smartart-3d-drawing-solid.d.ts.map