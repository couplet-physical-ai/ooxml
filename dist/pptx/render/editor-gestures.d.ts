import type { GestureSnap, GestureTransform } from './editor-gesture-frames.js';
import type { InteractionBox, ResizeHandleId } from './element-interaction.js';
import type { SnapGuideInput, SnapLine, SnapSibling } from './snap-guides.js';
export type { GestureSnap, GestureTransform } from './editor-gesture-frames.js';
/**
 * Pointer gesture driver for the editing overlay: move / resize / rotate, used
 * by all five bindings.
 *
 * The per-frame maths is `editor-gesture-frames` (the shared
 * `element-interaction` helpers, `createRotationDrag` and the snap models);
 * this module only owns the pointer-event lifecycle (dead zone, window
 * listeners, cancel). A binding supplies what differs through its deps: the
 * boxes, the snap settings, the minimum size, the ids a multi-selection drag
 * ignores when snapping, its own snap model, a mid-gesture lock re-check, and
 * what a preview frame or the end of the gesture writes.
 *
 * The public surface (`begin`) takes a {@link PointerLike} plain object
 * instead of a real `PointerEvent`, so it is testable without constructing DOM
 * events. A `PointerEvent` (or a `MouseEvent`, which has no `pointerId`)
 * satisfies it structurally. `begin` never calls `preventDefault` /
 * `stopPropagation`; the caller's `pointerdown` handler does that.
 */
export type GestureKind = 'move' | 'resize' | 'rotate';
/** The subset of a `PointerEvent` this module needs. */
export interface PointerLike {
    clientX: number;
    clientY: number;
    /**
     * Absent on a `mousedown` (a `MouseEvent`): the gesture then follows any
     * pointer, as there is only one mouse.
     */
    pointerId?: number;
    shiftKey: boolean;
}
export interface GestureDeps {
    /** Current stage scale (screen px per element px). */
    getScale(): number;
    /**
     * Element geometry at gesture start (element px). `kind` lets a binding
     * leave the rotation out of a move or resize box when it resizes axis-aligned.
     */
    getElementBox(id: string, kind: GestureKind): InteractionBox | undefined;
    /** Sibling boxes on the same slide, for snap-to-shape during a move. */
    getSiblings(): SnapSibling[];
    getSnapToGrid?(): boolean;
    getSnapToShape?(): boolean;
    getGridSize?(): number;
    getGuides?(): readonly SnapGuideInput[];
    /** Smallest width/height a resize may reach (the geometry default when absent). */
    getMinSize?(): number;
    /** Ids the shape snap ignores besides `id` itself (the rest of a dragged selection). */
    getSnapExcludeIds?(id: string): Iterable<string>;
    /** A binding's own move snap, replacing the grid and shape snap. */
    snapMove?(box: InteractionBox, id: string): GestureSnap;
    /**
     * Re-checked on every move: false (a lock arrived mid-gesture) ends the
     * gesture where it is, as an unmoved one, with no further frames.
     */
    canContinue?(id: string, kind: GestureKind): boolean;
    /** Overlay origin in client coordinates, for rotation pointer mapping. */
    getStageOrigin(): {
        left: number;
        top: number;
    };
    /** First movement past the dead zone (push history, mark interaction). */
    onStart(id: string, kind: GestureKind): void;
    /** Live preview: apply the geometry and render `lines` as snap guides. */
    onPreview(transform: GestureTransform, lines: readonly SnapLine[]): void;
    /** Gesture finished. `moved` is false for a plain tap (no dead-zone exit). */
    onEnd(transform: GestureTransform | null, moved: boolean, id: string): void;
}
export interface GestureController {
    /** Begin a gesture from a press. `handle` only for `resize`. */
    begin(kind: GestureKind, id: string, pointer: PointerLike, handle?: ResizeHandleId): void;
    isActive(): boolean;
    /** Abort listeners without emitting an end transform (teardown). */
    dispose(): void;
}
/** Dead zone in screen px before a pointerdown becomes a drag. */
export declare const DRAG_DEAD_ZONE_PX = 2;
export declare function createGestureController(deps: GestureDeps): GestureController;
//# sourceMappingURL=editor-gestures.d.ts.map