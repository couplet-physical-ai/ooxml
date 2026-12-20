export interface RotateHandlePlacementOptions {
    /** Angular's control is stage-local; the other bindings use its parent box. */
    getSelectionElement?: () => HTMLElement | null;
    getObstacleRoot?: () => HTMLElement | null;
    /** Omit for bindings without a stem. */
    stem?: HTMLElement | null;
}
/**
 * Keep Rotate reachable within its existing clip hierarchy. This owns only
 * the knob's individual translate and (when displaced) the stem's visibility.
 * No slide geometry, overflow, gesture anchor or export data is modified.
 */
export declare function attachRotateHandlePlacement(button: HTMLElement, options?: RotateHandlePlacementOptions): () => void;
//# sourceMappingURL=rotate-handle-attachment.d.ts.map