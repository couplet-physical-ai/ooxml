import type { InteractionBox } from './element-interaction.js';
/** Element geometry used by collective selection transforms. */
export interface SelectionTransformBox extends InteractionBox {
    id: string;
}
/** Union of all selected element boxes, or null for an empty selection. */
export declare function selectionBounds(boxes: readonly SelectionTransformBox[]): InteractionBox | null;
/** Move all boxes by the same slide-space delta. */
export declare function moveSelection(boxes: readonly SelectionTransformBox[], dx: number, dy: number): SelectionTransformBox[];
/**
 * Scale boxes from one selection boundary into another. Each element keeps its
 * relative position and size within the collective selection.
 */
export declare function resizeSelection(boxes: readonly SelectionTransformBox[], from: InteractionBox, to: InteractionBox): SelectionTransformBox[];
//# sourceMappingURL=selection-transform.d.ts.map