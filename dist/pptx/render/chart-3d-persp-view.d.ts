/**
 * PowerPoint's perspective 3D chart camera (`c:view3D/@rAngAx=0`: line3D,
 * area3D, surface3D), as a pure projection plus its three.js camera.
 *
 * Fitted to PowerPoint's own exports of the three-d-parity deck: the ends and
 * corners of every wall gridline in `gt/chart-10..12,16` were traced and a
 * camera fitted to them (0.4-2pt RMS per chart):
 *
 * - The plot is a box `w x h x d` (x categories, y values, z depth away from
 *   the viewer). It is yawed by `rotY` about its vertical centre line, then
 *   pitched toward the viewer by `0.92 * rotX` (the fitted pitch was
 *   13.6-14.0 degrees for every `rotX = 15` chart).
 * - The camera looks at the box centre from `diagonal / (2 tan(fov / 2))`
 *   away, `fov` being `c:view3D/c:perspective` in degrees (default 30): the
 *   box's bounding sphere just fills the field of view. The fitted distances
 *   were 1.8-1.9 box diagonals.
 *
 * A box point `(x, y, z)` (origin at the front-bottom-left corner) lands at
 * chart px `(cx + f X / Z, cy - f Y / Z)`, `(X, Y, Z)` being the point in
 * camera space; {@link fitPerspView} picks `f`, `cx`, `cy` so the box fills a
 * target rect.
 *
 * @module chart-3d-persp-view
 */
import type * as THREE from 'three';
import type { PerspOblique } from './chart-3d-persp-oblique.js';
type ThreeModule = typeof THREE;
/** Fitted pitch per degree of `rotX`. */
export declare const PERSP_PITCH_PER_ROTX = 0.92;
/** `c:perspective` default: the field of view in degrees. */
export declare const PERSP_DEFAULT_FOV = 30;
export interface PerspBox {
    w: number;
    h: number;
    d: number;
}
export interface PerspCamera {
    box: PerspBox;
    /** Yaw (`rotY`) in radians: positive brings the box's right end toward the viewer. */
    yaw: number;
    /** Pitch in radians: positive tips the top of the box away (the viewer looks down). */
    pitch: number;
    /** Camera distance from the box centre, world units. */
    dist: number;
    /** Set for a right-angle-axes chart: an oblique projection instead (`chart-3d-persp-oblique.ts`). */
    oblique?: PerspOblique;
}
export interface PerspView extends PerspCamera {
    /** Focal length: chart px per world unit at unit depth. */
    focal: number;
    /** Chart px of the box centre. */
    cx: number;
    cy: number;
}
/** Camera-space coordinates `(X, Y, Z)` of a box point; `Z` is the depth ahead of the camera. */
export declare function perspToCamera(camera: PerspCamera, p: readonly [number, number, number]): [number, number, number];
/** Chart px of a box point. */
export declare function perspToScreen(view: PerspView, p: readonly [number, number, number]): {
    x: number;
    y: number;
};
/** The camera for a box and its `c:view3D` angles (degrees), before scale and placement. */
export declare function perspCameraFor(box: PerspBox, rotXDeg: number, rotYDeg: number, fovDeg?: number): PerspCamera;
/** Bounds of the projection of `points` (default: the box corners) at focal 1, box centre at (0, 0). */
export declare function perspUnitBounds(camera: PerspCamera, points?: ReadonlyArray<readonly [number, number, number]>): {
    minX: number;
    maxX: number;
    minY: number;
    maxY: number;
};
/**
 * Scale and place a camera so the projection of `points` (default: the box
 * corners) fits inside `rect` (chart px) as large as it can, centred in it
 * (`gt/chart-11`, a box too wide for its rect, sits midway down it).
 */
export declare function fitPerspView(camera: PerspCamera, rect: {
    left: number;
    top: number;
    right: number;
    bottom: number;
}, points?: ReadonlyArray<readonly [number, number, number]>): PerspView;
/**
 * Where the view ray through chart px `(sx, sy)` meets the horizontal box
 * plane at height `y`, as box `(x, z)`; `null` when the ray runs parallel to
 * it or meets it behind the camera.
 */
export declare function perspScreenToPlaneY(view: PerspView, sx: number, sy: number, y: number): {
    x: number;
    z: number;
} | null;
/**
 * A three.js camera that renders box-space geometry exactly where
 * {@link perspToScreen} puts it, on a canvas of `svgWidth x svgHeight` chart
 * px. It sits at the origin looking down -Z with an off-centre projection;
 * place the box group with {@link perspBoxMatrix}.
 */
export declare function buildPerspCamera(three: ThreeModule, view: PerspView, svgWidth: number, svgHeight: number): THREE.Camera;
/** The matrix taking box space to the view space of {@link buildPerspCamera}. */
export declare function perspBoxMatrix(three: ThreeModule, view: PerspCamera): THREE.Matrix4;
export {};
//# sourceMappingURL=chart-3d-persp-view.d.ts.map