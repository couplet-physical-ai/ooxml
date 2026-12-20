/**
 * Wall and floor gridlines of the perspective 3D chart box
 * (`chart-3d-persp-layout.ts`), in box space.
 *
 * A column-style box (values up the y axis) draws each value tick on the
 * left wall and the back wall; a horizontal bar box (values along x, as
 * PowerPoint's `c:barDir="bar"` draws them) draws them on the floor and the
 * back wall. Both keep the floor's front and right outer edges.
 *
 * @module chart-3d-persp-gridlines
 */
import type { PerspGridline } from './chart-3d-persp-layout.js';
import type { PerspBox } from './chart-3d-persp-view.js';
export declare function buildPerspGridlines(box: PerspBox, range: {
    min: number;
    max: number;
    majorUnit: number;
}, horizontal: boolean): PerspGridline[];
//# sourceMappingURL=chart-3d-persp-gridlines.d.ts.map