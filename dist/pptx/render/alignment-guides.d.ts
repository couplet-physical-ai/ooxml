/**
 * alignment-guides.ts: pure helpers for the View > H/V Guides feature
 * (draggable alignment guides), shared across bindings. Framework-free so it
 * unit-tests in isolation.
 *
 * Distinct from `snap-guides.ts`, which computes snap geometry while dragging;
 * this module owns the persistent guide list CRUD (`Guide` carries an `id`).
 */
import type { CanvasSize } from '../types.js';
/** A single alignment guide, positioned in authored slide pixels. */
export interface Guide {
    id: string;
    axis: 'h' | 'v';
    position: number;
}
/**
 * Build a new guide centred on the slide: horizontal guides sit at half the
 * slide height, vertical guides at half the width. `id` is supplied by the
 * caller so the source stays pure.
 */
export declare function createGuide(id: string, axis: 'h' | 'v', canvas: CanvasSize): Guide;
/**
 * Return `guides` with the matching guide moved to `position`, clamped to the
 * slide bounds for its axis (h -> [0, height], v -> [0, width]).
 */
export declare function moveGuide(guides: Guide[], id: string, position: number, canvas: CanvasSize): Guide[];
/** Return `guides` without the guide whose id matches. */
export declare function removeGuide(guides: Guide[], id: string): Guide[];
//# sourceMappingURL=alignment-guides.d.ts.map