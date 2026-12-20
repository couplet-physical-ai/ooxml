import type { EditorCore } from './editor-core.js';
/** Why a building-block action is not available, or why an operation did not run. */
export type SpreadsheetBlockFailureCode = 
/** Not connected, no workbook open, or a file is still loading. */
'not-ready'
/** The workbook is read-only (Viewing, a `viewer` role, a read-only file or `capabilities.edit`). */
 | 'read-only'
/** Sheet protection forbids it on the active sheet. */
 | 'protected'
/** The host hid the command (`hiddenActions` or `customization`). */
 | 'hidden' | 'nothing-to-undo' | 'nothing-to-redo'
/** The workflow needs a host callback (`onOpenFormatCells`, ...) that was not passed. */
 | 'no-host-action'
/** The cell edit in progress failed validation, so the action was refused. */
 | 'edit-invalid'
/** Not possible here for another reason (the selection or the command does not allow it). */
 | 'unavailable';
export interface SpreadsheetBlockActionState {
    /** The action would run now; when false, `reason` says why. */
    available: boolean;
    reason?: SpreadsheetBlockFailureCode;
}
export type SpreadsheetBlockResult = {
    ok: true;
} | {
    ok: false;
    code: SpreadsheetBlockFailureCode;
};
/** Ribbon commands behind the toolbar actions. */
declare const COMMANDS: {
    readonly undo: 'edit.undo';
    readonly redo: 'edit.redo';
    readonly bold: 'home.bold';
    readonly italic: 'home.italic';
    readonly underline: 'home.underline';
    readonly fontFamily: 'home.font-name';
    readonly fontSize: 'home.font-size';
    readonly alignment: 'home.align-left';
    readonly numberFormat: 'home.number-format';
};
/** Host workflows: available when the host passed the callback (and, for edits, can edit now). */
declare const WORKFLOWS: {
    readonly openShareDialog: 'onOpenShareDialog';
    readonly settings: 'onOpenSettings';
    readonly formatCells: 'onOpenFormatCells';
    readonly findReplace: 'onOpenFindReplace';
    readonly insertFunction: 'onOpenInsertFunction';
};
/** Host callbacks that replace a built-in UI: available while connected with the callback passed. */
declare const HOST_CALLBACKS: {
    readonly validationAlert: 'onOpenValidationAlert';
    readonly contextMenu: 'onContextMenu';
};
/** Operations that run without a host callback. */
declare const OPERATIONS: readonly ['find', 'replace', 'applyFormatCells', 'insertFunctionCall'];
export type SpreadsheetBlockActionId = keyof typeof COMMANDS | keyof typeof WORKFLOWS | keyof typeof HOST_CALLBACKS | (typeof OPERATIONS)[number];
export type SpreadsheetBlockAvailability = Record<SpreadsheetBlockActionId, SpreadsheetBlockActionState>;
/**
 * The availability of every building-block action, keyed like `getToolbarProps().enabled`:
 * `available` always equals that flag, and `reason` says why it is false.
 */
export declare function spreadsheetBlockAvailability(core: EditorCore): SpreadsheetBlockAvailability;
export {};
