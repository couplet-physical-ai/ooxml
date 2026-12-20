/**
 * Merge Shapes (Shape Format > Merge Shapes): Union, Combine, Fragment,
 * Intersect and Subtract, as one pure planning function every binding calls.
 *
 * PowerPoint's rules, reproduced here:
 * - Two or more shapes (autoshapes, freeforms, text boxes) are required.
 * - The result is a freeform (`a:custGeom`) that takes the FIRST-selected
 *   shape's formatting and text; Fragment gives every piece that formatting.
 * - Subtract removes every other shape from the first-selected one.
 * - The result sits where the first-selected shape sat in the z-order.
 * - An operation that leaves nothing (Intersect of disjoint shapes) is a no-op.
 *
 * The binding applies the returned plan with {@link applyMergeShapesPlan} in
 * ONE history step and selects `plan.created`.
 *
 * @module render/merge-shapes/merge-shapes
 */
import type { MergeShapeOperation, PptxElement, ShapePptxElement } from 'ooxml-core/pptx';
export type { MergeShapeOperation } from 'ooxml-core/pptx';
/** PowerPoint's menu order. */
export declare const MERGE_SHAPE_OPERATIONS: readonly MergeShapeOperation[];
/** Element types PowerPoint lets you merge: autoshapes, freeforms, text boxes. */
export declare function isMergeableElement(el: PptxElement | null | undefined): boolean;
/** Whether Merge Shapes is available for this selection (two or more mergeable shapes). */
export declare function canMergeShapes(selected: readonly (PptxElement | null | undefined)[]): boolean;
/** What a merge does to the slide: which elements go, which new ones come. */
export interface MergeShapesPlan {
    operation: MergeShapeOperation;
    /** Ids of the merged source elements, all of which are removed. */
    removedIds: string[];
    /** The first-selected source, whose z-position the result takes. */
    primaryId: string;
    /** The new freeform shape(s), in paint order. */
    created: ShapePptxElement[];
}
export interface MergeShapesOptions {
    /** Id factory for the new shapes (defaults to core's `createEditorId`). */
    createId?: () => string;
}
/**
 * Plan `operation` over `selected` (in SELECTION order: the first entry is the
 * shape whose formatting survives). Non-mergeable entries are ignored. Returns
 * null when fewer than two shapes qualify or the result is empty.
 */
export declare function planMergeShapes(operation: MergeShapeOperation, selected: readonly PptxElement[], options?: MergeShapesOptions): MergeShapesPlan | null;
/**
 * The slide's element list after `plan`: the sources removed and the new
 * shapes inserted where the first-selected source was.
 */
export declare function applyMergeShapesPlan(elements: readonly PptxElement[], plan: MergeShapesPlan): PptxElement[];
//# sourceMappingURL=merge-shapes.d.ts.map