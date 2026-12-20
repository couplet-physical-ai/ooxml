/**
 * master-view-crud.ts: the decision layer behind PowerPoint's Slide Master
 * view sidebar commands (Insert/Duplicate/Delete/Rename Layout and Slide
 * Master).
 *
 * Splits into two pure-ish pieces:
 * - {@link masterViewCrudActions}: a synchronous, framework-neutral
 *   descriptor of which buttons a binding's sidebar should show, enabled or
 *   disabled, so no binding re-derives PowerPoint's "can't delete the last
 *   master" / "can't delete a layout slides still use" rules itself.
 * - {@link applyMasterViewCrudAction}: the async bridge to
 *   `ooxml-core/pptx`'s `master-layout-crud` module (which performs the
 *   actual ZIP surgery), returning the master-view selection a binding
 *   should move to afterwards (the new layout/master it just created, or the
 *   owning master after a delete).
 *
 * @module render/master-view-crud
 */
import type { LayoutDefinition, MasterLayoutCrudFailure, PptxData, PptxHandler } from 'ooxml-core/pptx';
import type { MasterViewTarget } from './master-view.js';
/** One Slide Master view sidebar command. */
export type MasterViewCrudActionId = 'addLayout' | 'duplicateLayout' | 'deleteLayout' | 'renameLayout' | 'addMaster' | 'duplicateMaster' | 'deleteMaster' | 'renameMaster';
/** A framework-neutral descriptor for one sidebar button. */
export interface MasterViewCrudAction {
    id: MasterViewCrudActionId;
    /** i18n key for the button label (`pptx.masterView.<id>`). */
    labelKey: string;
    enabled: boolean;
    /** i18n key explaining why the button is disabled, set only when it is. */
    disabledReasonKey?: string;
}
/**
 * The i18n key a binding should show when {@link applyMasterViewCrudAction}
 * refuses a command. Core reports a single `inUse` reason for both part
 * kinds, so the copy is picked by the command that was attempted.
 */
export declare function masterViewCrudFailureKey(id: MasterViewCrudActionId, reason: MasterLayoutCrudFailure['reason']): string;
/**
 * The eight Slide Master view sidebar commands for the current selection,
 * each already resolved to enabled/disabled with the i18n key a binding
 * needs to explain why (`pptx.masterView.layoutInUse` /
 * `masterInUse` / `lastMaster`). Returns `[]` outside the "slides" tab (the
 * Notes/Handout master panes have no layout gallery to act on).
 */
export declare function masterViewCrudActions(data: PptxData, target: MasterViewTarget | null | undefined): MasterViewCrudAction[];
/** Extra input a command needs beyond `target`: a new name, or a layout definition for `addLayout`. */
export interface MasterViewCrudActionOptions {
    name?: string;
    layoutDefinition?: LayoutDefinition;
}
/** {@link applyMasterViewCrudAction} success: the selection to move to. */
export interface MasterViewCrudApplySuccess {
    ok: true;
    handler: PptxHandler;
    data: PptxData;
    target: MasterViewTarget;
}
export type MasterViewCrudApplyResult = MasterViewCrudApplySuccess | MasterLayoutCrudFailure;
/**
 * Run one Slide Master view sidebar command against `ooxml-core/pptx`'s
 * `master-layout-crud` module, and resolve the selection the sidebar should
 * move to afterwards: the layout/master the command just created, or the
 * owning master once a delete removes the current selection.
 *
 * `options.name` is required for `renameLayout` / `renameMaster`;
 * `options.layoutDefinition` is optional for `addLayout` (a default
 * title-only layout is generated when omitted, see `insertLayout` in core).
 *
 * The command saves `data.slides` and reloads the edited package through a
 * FRESH handler, so a binding hands it the slides as they are now (not the
 * deck as it was loaded) and adopts only `result.handler` and the masters
 * from `result.data`. It keeps its own slides: the reloaded ones carry no
 * loaded pictures, and nothing the command changes lives on them. And it
 * keeps the previous handler undisposed, since the slides on screen and the
 * undo stack still show that handler's pictures (disposing it revokes their
 * Blob URLs). Then the binding forgets the undo and redo steps that would
 * bring back a part the command removed (`forgetStepsUsingRemovedParts` in
 * `./master-view-crud-history`).
 */
export declare function applyMasterViewCrudAction(handler: PptxHandler, data: PptxData, action: MasterViewCrudActionId, target: MasterViewTarget, options?: MasterViewCrudActionOptions): Promise<MasterViewCrudApplyResult>;
//# sourceMappingURL=master-view-crud.d.ts.map