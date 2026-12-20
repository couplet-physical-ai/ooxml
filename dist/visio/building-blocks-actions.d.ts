import type { ViewerState } from './controller.js';
import type { DiagramToolbarHostCallbacks } from './building-blocks-toolbar.js';
/**
 * Framework-free availability of every building-block action: whether it would run now and, when
 * not, why. Reasons are codes, not English, so a host shows its own feedback in its own language.
 * The flat `can...` flags of `diagramToolbarProps` are `actions[id].available`.
 */
export type DiagramActionFailureCode = 
/** No drawing yet, or one is still loading. */
'not-ready'
/** Another edit is still being applied. */
 | 'busy'
/** Editing is off: host permission, a `viewer` role, a read-only file or `capabilities.edit`. */
 | 'read-only'
/** The drawing has no editable source (a legacy or converted format): view only. */
 | 'no-source' | 'no-page' | 'no-selection'
/** Grouping needs at least two shapes. */
 | 'needs-multiple'
/** The selection includes a shape of another page. */
 | 'off-page' | 'nothing-to-undo' | 'nothing-to-redo'
/** The zoom is already at its limit. */
 | 'zoom-limit'
/** The host did not supply the callback that renders this dialog. */
 | 'not-enabled';
export type DiagramActionId = 'undo' | 'redo' | 'duplicate' | 'group' | 'ungroup' | 'delete' | 'cut' | 'copy' | 'paste' | 'draw' | 'zoomIn' | 'zoomOut' | 'fit' | 'openFile' | 'pageSetup' | 'settings' | 'share';
export interface DiagramActionState {
    /** The action would run now; when false, `reason` says why. */
    readonly available: boolean;
    readonly reason?: DiagramActionFailureCode;
    /** The control only asks the host to show its own dialog (the building blocks mount none). */
    readonly needsHostUi: boolean;
}
export type DiagramActions = Readonly<Record<DiagramActionId, DiagramActionState>>;
export declare function describeDiagramActions(state: Pick<ViewerState, 'canEdit' | 'edit' | 'loading' | 'document' | 'pageIndex' | 'zoom' | 'selectedShapes'>, callbacks?: DiagramToolbarHostCallbacks): DiagramActions;
