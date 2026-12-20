/**
 * master-view-crud-history.ts: the undo and redo steps a Slide Master view
 * command leaves behind when it removed parts from the package.
 *
 * Delete Layout and Delete Slide Master remove the layout (or the master and
 * all its layouts) from the package, which the undo stack cannot put back.
 * The delete is allowed because no slide uses the layout NOW, but an older
 * undo step (or an undone redo step) can still have a slide on it: restoring
 * that step makes the next save write a slide relationship to a part that is
 * not in the package, and a later Insert Layout that reuses the file name
 * silently gives the slide a different layout. So after a command the binding
 * calls {@link forgetStepsUsingRemovedParts}, which forgets the steps that would
 * bring back what it removed (`EditorHistoryController.forget`).
 *
 * @module render/master-view-crud-history
 */
import type { PptxData, PptxSlide, PptxSlideMaster } from 'ooxml-core/pptx';
/** The part of an undo or redo step that can refer to a slide master or layout. */
export interface SlideMasterHistoryStep {
    readonly slides: readonly Pick<PptxSlide, 'layoutPath'>[];
    /** The masters, in a binding whose steps restore them too. */
    readonly slideMasters?: readonly PptxSlideMaster[] | undefined;
}
/**
 * The slide master and layout part paths `before` has and `after` no longer
 * has: the layout Delete Layout removed, or the master Delete Slide Master
 * removed with every one of its layouts. Empty after any other command.
 */
export declare function removedSlideMasterParts(before: Pick<PptxData, 'slideMasters'>, after: Pick<PptxData, 'slideMasters'>): string[];
/**
 * True when restoring `step` would bring back a part in `removed`: one of its
 * slides is on a removed layout, or (in a step that restores the masters) its
 * masters still hold a removed master or layout, which would offer it in the
 * sidebar and the layout galleries again.
 */
export declare function historyStepUsesParts(step: SlideMasterHistoryStep, removed: ReadonlySet<string>): boolean;
/**
 * After a Slide Master view command took the deck from `before` to `after`,
 * forget every undo and redo step that would bring back a part it removed
 * (nothing, unless it was a delete). In a binding whose steps restore the
 * masters too, every step taken before a delete still holds what it removed,
 * so a delete leaves no undo step there.
 */
export declare function forgetStepsUsingRemovedParts(forget: (reaches: (step: SlideMasterHistoryStep) => boolean) => void, before: Pick<PptxData, 'slideMasters'>, after: Pick<PptxData, 'slideMasters'>): void;
//# sourceMappingURL=master-view-crud-history.d.ts.map