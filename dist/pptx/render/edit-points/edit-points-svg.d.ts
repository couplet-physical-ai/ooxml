import type { EditGeometryPen } from './edit-points-pen.js';
import type { EditPoint } from './edit-points-types.js';
/**
 * Feed `d` into `pen`, mapping every coordinate through `map` (for scaling a
 * path's own coordinate space onto the element box).
 */
export declare function feedSvgPath(pen: EditGeometryPen, d: string, map?: (point: EditPoint) => EditPoint): void;
//# sourceMappingURL=edit-points-svg.d.ts.map