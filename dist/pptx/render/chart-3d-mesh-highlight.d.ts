import type { Chart3DMarkHit } from './chart-3d-interaction.js';
import type { ChartPartRef } from './chart-view-model.js';
/** The subset of a `THREE.MeshPhongMaterial`/`MeshStandardMaterial` this needs. */
export interface HighlightableMaterial {
    emissive: {
        set: (color: string) => void;
    };
    emissiveIntensity: number;
}
/** One mesh's material(s): a single material, or a per-face array (a multi-material mesh). */
export type HighlightableMaterialRef = HighlightableMaterial | readonly HighlightableMaterial[];
/**
 * Apply (or clear) the selected-mark emissive highlight across a scene's
 * mark meshes. `entries` pairs each mesh's own (series, point) reference with
 * its material (or, for a multi-material mesh, every material in its
 * per-face array); every entry not matching `part` is reset to no highlight.
 */
export declare function applyChart3DMeshHighlight(entries: ReadonlyArray<{
    mark: Chart3DMarkHit;
    material: HighlightableMaterialRef;
}>, part: ChartPartRef | null): void;
//# sourceMappingURL=chart-3d-mesh-highlight.d.ts.map