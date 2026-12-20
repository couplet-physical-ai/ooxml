/**
 * WebGL objects for the banded 3-D Surface (`chart-3d-persp-surface.ts`):
 * flat-shaded band triangles, or coloured band lines for a wireframe, plus an
 * invisible unclipped grid mesh for picking (a wireframe's hairlines are too
 * thin to hit).
 *
 * @module chart-3d-persp-surface-mesh
 */
import type { PptxChartData } from 'ooxml-core/pptx';
import type * as THREE from 'three';
import type { PerspChartLayout } from './chart-3d-persp-layout.js';
type ThreeModule = typeof THREE;
export interface SurfaceMarks {
    group: THREE.Group;
    pickTarget: THREE.Mesh;
    rebuild: (override?: {
        seriesIndex: number;
        pointIndex: number;
        value: number;
    }) => void;
    dispose: () => void;
}
/** Build the surface's objects into a box-space group. */
export declare function buildSurfaceMarks(three: ThreeModule, chartData: PptxChartData, layout: PerspChartLayout, palette: readonly string[]): SurfaceMarks;
export {};
//# sourceMappingURL=chart-3d-persp-surface-mesh.d.ts.map