import type { SnapBox, SnapGuide } from './snap-guides.js';
/**
 * The span-guide move snap: the box snaps to the closest edge or centre of the
 * other boxes (drawing span guides that cover both), then to the grid, then to
 * the user's ruler guides. The Angular canvas draws this model; it moved here
 * from `SlideCanvasComponent` with its move gesture, which now runs on the
 * shared `createGestureController` and plugs this in as its `snapMove`.
 */
/** A user ruler guide: `axis: 'x'` is a vertical line at x = `pos`. */
export interface SpanSnapRulerGuide {
    axis: 'x' | 'y';
    pos: number;
}
export interface SpanSnapMoveOptions {
    /** The other boxes on the stage (the moving one left out). */
    others: readonly SnapBox[];
    /** Snap distance in slide px (the screen distance divided by the zoom). */
    threshold: number;
    snapToShape: boolean;
    /** Grid spacing applied after the shape snap, or null for no grid snap. */
    gridSize: number | null;
    /** Ruler guides applied last, or null when guide snapping is off. */
    rulerGuides: readonly SpanSnapRulerGuide[] | null;
}
/** Where a moving box lands and the span guides to draw for it. */
export interface SpanSnapMoveResult {
    x: number;
    y: number;
    guides: SnapGuide[];
}
export declare function snapMoveToSpanGuides(box: SnapBox, options: SpanSnapMoveOptions): SpanSnapMoveResult;
//# sourceMappingURL=span-snap-move.d.ts.map