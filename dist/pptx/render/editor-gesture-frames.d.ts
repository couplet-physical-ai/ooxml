import type { InteractionBox, Point, ResizeHandleId } from './element-interaction.js';
import type { SnapGuideInput, SnapLine, SnapSibling } from './snap-guides.js';
/**
 * The pure per-frame maths behind `createGestureController`: one function per
 * gesture kind that turns the gesture's start box and the pointer's travel
 * into the next box. Split from `editor-gestures.ts`, which owns only the
 * pointer lifecycle, so each rule is testable without dispatching events.
 */
/** Live geometry emitted during and at the end of a gesture (element px). */
export interface GestureTransform {
    id: string;
    x: number;
    y: number;
    width: number;
    height: number;
    rotation: number;
}
/** A snapped move position and the alignment lines to draw for it. */
export interface GestureSnap {
    x: number;
    y: number;
    lines: readonly SnapLine[];
}
/** What a move frame needs to know about the stage's snap settings. */
export interface MoveFrameOptions {
    scale: number;
    snapToGrid: boolean;
    gridSize: number;
    snapToShape: boolean;
    siblings: readonly SnapSibling[];
    /** Ids the shape snap ignores: the dragged element, or a whole multi-selection. */
    excludeIds: ReadonlySet<string>;
    guides: readonly SnapGuideInput[];
    /**
     * A binding's own snap model, replacing the grid and shape snap above (the
     * Angular canvas keeps its span guides and ruler-guide snap this way).
     */
    snapMove?: (box: InteractionBox, id: string) => GestureSnap;
}
export declare function toGestureTransform(id: string, box: InteractionBox): GestureTransform;
/** The box a move of `dx`/`dy` screen px lands on, snapped, plus its guide lines. */
export declare function computeMoveFrame(id: string, start: InteractionBox, dx: number, dy: number, options: MoveFrameOptions): [GestureTransform, readonly SnapLine[]];
/** What a resize frame needs beyond the handle and the travel. */
export interface ResizeFrameOptions {
    scale: number;
    /** Shift held: a corner handle keeps the start box's aspect ratio. */
    lockAspect: boolean;
    /** Smallest width/height the resize may reach; the geometry default when absent. */
    minSize?: number;
    /** Grid spacing the dragged edges snap to, or null for no grid snap. */
    gridSize: number | null;
}
/** The box a resize of `dx`/`dy` screen px on `handle` lands on. */
export declare function computeResizeFrame(id: string, start: InteractionBox, handle: ResizeHandleId | undefined, dx: number, dy: number, options: ResizeFrameOptions): GestureTransform;
/** A rotation drag anchored to the press (see `createRotationDrag`). */
export declare function startRotationFrame(start: InteractionBox, press: Point): (pointer: Point) => number;
/** The box with the rotation the pointer asks for; Shift snaps to 15 degrees. */
export declare function computeRotateFrame(id: string, start: InteractionBox, rotate: ((pointer: Point) => number) | undefined, pointer: Point, shift: boolean): GestureTransform;
//# sourceMappingURL=editor-gesture-frames.d.ts.map