import type { EditorCore } from './editor-core.js';
import type { SurfaceActionContext } from './surface-actions.js';
import type { FormatCellsOperations } from './surface-workflows.js';
/** Whether an editing operation may run now (connected, loaded, editable). Read at every call. */
export declare function canEditNow(core: EditorCore): boolean;
/** Commits the cell edit in progress; a refusal is reported as `validation-error`. */
export declare function commitPending(core: EditorCore): boolean;
export declare function actionContext(core: EditorCore): SurfaceActionContext;
export declare function formatCellsOperations(core: EditorCore): FormatCellsOperations;
