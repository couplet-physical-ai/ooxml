/**
 * chart-3d-shading.ts: PowerPoint's flat chart-space shading of a 3D chart's
 * box faces. The per-face table lives in `ooxml-core/chart` (the shared 3-D
 * painter uses it too); this module re-exports it and keeps the normal-based
 * shading of the `c:shape` bar families the WebGL scene needs.
 *
 * @module chart-3d-shading
 */
export { buildChart3DBoxFaceColors, shadeChart3DFace, type Chart3DFace } from 'ooxml-core/chart';
/**
 * PowerPoint's flat chart-space shade for a surface of a `c:shape` bar with
 * unit world normal `(nx, ny, nz)` (x right, y up, z toward the viewer), as
 * a multiplier of the base colour: the quadratic form
 * `cx nx^2 + cy ny^2 + cz nz^2`, which for a box's axis-aligned faces is
 * exactly the per-face table above.
 */
export declare function chart3DNormalShade(shape: string | undefined, nx: number, ny: number, nz: number): number;
//# sourceMappingURL=chart-3d-shading.d.ts.map