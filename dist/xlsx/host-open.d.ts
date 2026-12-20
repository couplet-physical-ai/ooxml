import type { EditorCore } from './editor-core.js';
import type { SurfaceActionName } from './surface-actions.js';
/** Whether the workflow's host callback is installed and its edit rights are there now. */
export declare function workflowAvailable(core: EditorCore, name: SurfaceActionName): boolean;
/**
 * Calls the host callback of workflow `name` with its request. False (and nothing called) when
 * the callback is missing, the editor lacks the rights now, or a pending cell edit cannot be
 * committed.
 */
export declare function openWorkflow(core: EditorCore, name: SurfaceActionName): boolean;
