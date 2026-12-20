/**
 * Translucent lit SmartArt solids (framework-agnostic, pure).
 *
 * Basic Venn caches its circles as `accent1` at `a:alpha 50000`, and every
 * bevel / scene quick style keeps that alpha on the solid. PowerPoint blends
 * each solid ONCE: a face-on circle of Polished, Brick or Sunset reads exactly
 * the 50% blend of the flat style (`#89afc0` over white, `gt/sa-076.webp`),
 * and an overlap reads two layers (75%). Painting every surface of the solid
 * translucently (front cap, back cap and bevel bands all stacked) read 75% on
 * a single circle, so the three.js layer culls the surfaces facing away from
 * the camera; {@link orientSmartArt3DTriangles} makes each triangle's winding
 * agree with its shading normal so that culling is by the normal the lighting
 * already uses.
 *
 * `clear` (`a:sp3d/@prstMaterial`, Venn's Cartoon and Metallic Scene) is a
 * glass: a face-on surface keeps a fifth of its fill's alpha (the Cartoon
 * export reads a 50% circle as a 10% blend, `#e8eef2`, and its overlap as the
 * 19% of two such layers), while a surface tilted away from the view grows
 * denser, up to past the fill's own alpha at the silhouette (the Cartoon
 * bevel band reads a 59-66% blend next to the outline).
 * {@link smartArt3DSurfaceAlpha} is that curve.
 *
 * @module render/smartart-3d-translucency
 */
import type { SmartArt3DLightModel } from './smartart-3d-lighting.js';
import type { SolidTriangles } from './smartart-3d-solid-geometry.js';
import type { SmartArt3DMesh, Vec3 } from './smartart-3d-types.js';
/** Whether a material paints its fill as a see-through glass. */
export declare function isSmartArt3DGlassMaterial(material: string | undefined): boolean;
/**
 * The alpha to paint a surface at.
 *
 * @param opacity - the fill's own alpha (1 for an opaque fill).
 * @param facing - cosine between the surface normal and the view direction
 *   (1 face-on, 0 edge-on).
 */
export declare function smartArt3DSurfaceAlpha(material: string | undefined, opacity: number, facing: number): number;
/**
 * Per-vertex alphas for a triangle list, from each vertex normal against the
 * view (the direction to `eye` under a perspective camera, else `+z`).
 */
export declare function smartArt3DVertexAlphas(positions: readonly number[], normals: readonly number[], material: string | undefined, opacity: number, eye?: Vec3): Float32Array;
/**
 * Flip every triangle whose winding disagrees with its (averaged) shading
 * normal, in place, so counter-clockwise winding means "faces along the
 * normal" and back-face culling hides exactly the surfaces facing away.
 */
export declare function orientSmartArt3DTriangles(triangles: SolidTriangles): void;
/** Whether a lit mesh is see-through (a fill alpha below 1 or a glass material). */
export declare function isSmartArt3DTranslucentMesh(mesh: SmartArt3DMesh): boolean;
/**
 * The light model a glass surface is painted with: its fill, unlit (only the
 * rig's face tint stays). The Cartoon export's bevel band is the plain fill
 * made denser toward the silhouette (`#456c7a` at the rim over white, the
 * fill at full alpha), with none of the brightening an opaque bevel band
 * gets from the key light; the alpha ramp alone draws it.
 */
export declare function smartArt3DGlassLightModel(model: SmartArt3DLightModel): SmartArt3DLightModel;
//# sourceMappingURL=smartart-3d-translucency.d.ts.map