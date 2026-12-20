/**
 * Pure surface-chart 3D geometry helpers (framework- and three-agnostic).
 *
 * The hosted surface scene ({@link createSurfaceChart3DScene}) feeds these
 * the `three` module `<pptx-three-view>` loaded, so the library stays an
 * optional import while the grid maths (plane subdivision -> height/colour displacement,
 * world-space label anchors) lives here as small, separately testable units.
 */
import type * as THREE from 'three';
/** The subset of the `three` module surface the geometry builder uses. */
type ThreeModule = typeof THREE;
/** Maximum height displacement (world units) for a normalised value of 1. */
export declare const MAX_HEIGHT = 1.5;
/** Grid world extent (width along cols, depth along rows). */
export interface GridExtent {
    gridWidth: number;
    gridDepth: number;
}
/** Compute the world-space width/depth of the data grid. */
export declare function computeGridExtent(cols: number, rows: number): GridExtent;
/** A label to overlay over the canvas, with its world-space anchor point. */
export interface SurfaceLabel {
    /** Stable key for DOM reconciliation. */
    key: string;
    /** Display text. */
    text: string;
    /** World-space anchor [x, y, z] projected to screen each frame. */
    anchor: readonly [number, number, number];
    /** Logical axis the label belongs to (for styling). */
    axis: 'category' | 'series' | 'value';
}
/**
 * Build the surface mesh + wireframe geometries from the normalised height and
 * colour maps. The plane is subdivided to match the data grid, rotated into the
 * XZ plane, then each vertex is displaced in Y by its height and tinted by its
 * colour. Returns disposable geometries the caller adds to the scene.
 */
export declare function buildSurfaceGeometry(three: ThreeModule, cols: number, rows: number, heightMap: Float32Array, colorMap: Float32Array): {
    geometry: THREE.BufferGeometry;
    wireGeometry: THREE.BufferGeometry;
};
/**
 * World-space position of one surface-grid vertex `(row, col)`, matching the
 * EXACT vertex layout {@link buildSurfaceGeometry}'s rotated
 * `THREE.PlaneGeometry` produces (row -> depth segment / world Z, col ->
 * width segment / world X, height -> world Y). A caller placing a selection
 * marker or calibrating a value drag against a specific data point needs this
 * to land on the SAME point the rendered mesh does, rather than re-deriving
 * (and risking drifting from) the plane-geometry math.
 */
export declare function surfaceVertexWorldPosition(cols: number, rows: number, row: number, col: number, heightMap: Float32Array): readonly [number, number, number];
/**
 * Build the axis labels (category along the front edge, series along the right
 * edge, plus a single "Value" Y-axis label) as world-anchored {@link
 * SurfaceLabel}s. Category/series labels are thinned to at most `maxCat`/`maxSer`
 * entries to avoid clutter, mirroring the prior drei `Html` layout.
 */
export declare function buildSurfaceLabels(cols: number, rows: number, categoryLabels: ReadonlyArray<string>, seriesNames: ReadonlyArray<string>, maxCat?: number, maxSer?: number): SurfaceLabel[];
/** The `c:view3D` fields the camera placement cares about. */
export interface SurfaceCameraView3D {
    /** X-axis rotation in degrees (-90...90); PowerPoint's "elevation". */
    rotX?: number;
    /** Y-axis rotation in degrees (0...360); PowerPoint's "rotation". */
    rotY?: number;
}
/**
 * Camera placement that frames the whole grid.
 *
 * When `view3D` carries an authored `rotX` and/or `rotY`, the camera is
 * placed on a sphere around the target at the corresponding elevation/azimuth
 * (missing fields fall back to PowerPoint-like defaults, matching the 2D
 * engine's oblique-depth defaults so both presentations agree on an untagged
 * angle). When `view3D` is absent entirely (no `c:view3D` was authored), the
 * original fixed isometric-like offset is used unchanged, so charts nobody
 * has touched keep their exact prior framing.
 *
 * `rotX` (elevation) is clamped to (-90, 90) exclusive so the camera never
 * sits exactly on the vertical axis, which is a degenerate case for
 * `lookAt`/OrbitControls (an ill-defined up vector).
 */
export declare function computeCameraPlacement(cols: number, rows: number, view3D?: SurfaceCameraView3D): {
    position: readonly [number, number, number];
    target: readonly [number, number, number];
};
export {};
//# sourceMappingURL=surface-chart-3d-geom.d.ts.map