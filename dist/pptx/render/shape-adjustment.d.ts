/**
 * Shape-adjustment handles: PowerPoint's yellow `a:avLst` diamonds. Pure,
 * framework-agnostic math shared by all five bindings.
 *
 * Owns the adjustment scalar constants and the handle/drag descriptor types so
 * each binding consumes one copy rather than re-declaring them.
 *
 * A preset has ONE handle per adjustable parameter and many presets have
 * several (`callout3` has eight), so the entry point is
 * {@link getShapeAdjustmentHandleDescriptors}, returning an array. Placement and
 * drag scale are measured off the preset geometry by
 * `shape-adjustment-handles`; this module is the element-level policy around
 * it (lock check, element type, custom geometry) plus the round-rect helpers
 * the renderers use for `border-radius`.
 */
import type { PptxElement, PptxElementWithShapeStyle } from 'ooxml-core/pptx';
import type { AdjustmentAxisSolver } from './shape-adjustment-model.js';
export declare const SHAPE_ADJUSTMENT_MIN = 0;
export declare const SHAPE_ADJUSTMENT_MAX = 50000;
export declare const DEFAULT_ROUND_RECT_ADJUSTMENT = 16667;
/** Descriptor for one draggable adjustment handle (the amber diamond). */
export interface ShapeAdjustmentHandleDescriptor {
    /** The `a:avLst` guide name this handle writes (`adj`, `adj1`, ...). */
    key: string;
    /** Handle x offset in element-local px (origin = element top-left). */
    left: number;
    /** Handle y offset in element-local px. */
    top: number;
    /**
     * Current adjustment value in GUIDE units, not a 0-1 fraction. Most presets
     * range 0..50000 or 0..100000 and the angular ones run to 21,600,000.
     */
    value: number;
    cursor: string;
    /**
     * How this handle's drag resolves, measured off the preset geometry: one
     * entry per `a:avLst` guide it drives (callouts drive two). Absent only for
     * a caller that built a descriptor by hand.
     */
    solvers?: AdjustmentAxisSolver[];
}
/** Live drag state captured when an adjustment gesture starts. */
export interface ShapeAdjustmentDragState {
    elementId: string;
    key: string;
    shapeType: string;
    startClientX: number;
    startClientY: number;
    startAdjustment: number;
    startWidth: number;
    startHeight: number;
    moved: boolean;
    /** Copied from the descriptor the gesture started on. */
    solvers?: AdjustmentAxisSolver[];
    /**
     * The element's whole `a:avLst` map at gesture start.
     *
     * A binding writes `shapeAdjustments` as one object, so a drag that sent
     * only the guide it changed would DELETE every other authored adjustment on
     * a multi-adjust preset (a `quadArrow` would lose two of its three the first
     * time one was touched).
     */
    startAdjustments?: Record<string, number>;
}
export declare function clampShapeAdjustmentValue(value: number): number;
export declare function getRoundRectAdjustmentValue(element: PptxElementWithShapeStyle): number;
export declare function getRoundRectRadiusPx(element: PptxElementWithShapeStyle): number;
/**
 * Every adjustment handle `element` offers, in `a:avLst`/`a:ahLst`
 * declaration order.
 *
 * A `a:custGeom` shape with its own `a:ahXY`/`a:ahPolar` gets its handles from
 * {@link deriveCustomGeometryAdjustmentHandles} (evaluated off its OWN
 * `a:gdLst`, not the preset table, which would describe geometry nobody
 * paints for a freeform shape); a preset shape gets them from
 * `derivePresetAdjustmentHandles`. Empty when neither applies, or when the
 * element's `a:spLocks/@noAdjustHandles` forbids the affordance. The lock
 * check lives HERE rather than at each binding's overlay, so a locked shape
 * hides its amber diamonds in all five without five separate guards.
 */
export declare function getShapeAdjustmentHandleDescriptors(element: PptxElement): ShapeAdjustmentHandleDescriptor[];
/**
 * The FIRST adjustment handle for `element`, or `null`.
 *
 * Kept for callers that only ever showed one diamond; new view code should
 * render {@link getShapeAdjustmentHandleDescriptors} so a preset with several
 * adjustable parameters offers all of them.
 */
export declare function getShapeAdjustmentHandleDescriptor(element: PptxElement): ShapeAdjustmentHandleDescriptor | null;
/**
 * New adjustment value for a pointer delta (element px) from the gesture start.
 *
 * `deltaY` matters for every handle that does not travel horizontally (the
 * vertical arm of a `quadArrow`, a callout's leader line, the swing of a `pie`
 * wedge); it defaults to 0 so a caller that only tracks horizontal travel keeps
 * working.
 */
export declare function getDraggedShapeAdjustmentValue(state: ShapeAdjustmentDragState, deltaX: number, deltaY?: number): number;
/**
 * The whole `shapeAdjustments` map to write for a drag delta (element px).
 *
 * This is what a binding should write, not a single value: a callout handle
 * drives two guides at once (so resolving only
 * {@link getDraggedShapeAdjustmentValue} would move its leader line
 * horizontally and never vertically), and the result carries the element's
 * other adjustments forward so writing it cannot drop them.
 */
export declare function getDraggedShapeAdjustments(state: ShapeAdjustmentDragState, deltaX: number, deltaY?: number): Record<string, number>;
/**
 * Capture the drag state for an adjustment gesture starting on `descriptor`.
 *
 * Shared so no binding has to remember to copy the solver across (and so none
 * repeats the `shapeType` lower-casing that used to be needed).
 */
export declare function beginShapeAdjustment(element: PptxElement, descriptor: ShapeAdjustmentHandleDescriptor, clientX: number, clientY: number): ShapeAdjustmentDragState;
//# sourceMappingURL=shape-adjustment.d.ts.map