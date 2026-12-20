export type * from './types.js';
export * from './strings/index.js';
export * from './msgbox-style.js';
export { filterMacros, isVbaMacroName, isVbaModuleName, isVbaShortcut, macrosCommands, matchMacro, type VbaCommandState, type VbaMacrosCommands, } from './macros-model.js';
export { OfficeUiVbaMacrosDialog, VBA_MACROS_EVENTS, defineVbaMacrosDialog, type VbaMacrosEventDetail, } from './macros-dialog.js';
export { OfficeUiVbaTrustBar, VBA_TRUST_EVENTS, defineVbaTrustBar, vbaTrustBarState, } from './trust-bar.js';
export { OfficeUiVbaMsgBox, defineVbaMsgBox, type VbaMsgBoxResultDetail } from './msgbox.js';
export { OfficeUiVbaInputBox, defineVbaInputBox } from './inputbox.js';
export { askVbaInputBox, showVbaInputBox, showVbaMsgBox, type VbaInputBoxAnswer, type VbaInputBoxOptions, type VbaMsgBoxOptions, } from './vba-dialogs.js';
export { OfficeUiVbaCodePane, VBA_CODE_CHANGE_EVENT, defineVbaCodePane, type VbaCodePaneMetrics, } from './editor/code-pane.js';
export { OfficeUiVbaProjectTree, VBA_TREE_EVENTS, defineVbaProjectTree, } from './editor/project-tree.js';
export { IMMEDIATE_LINES, OfficeUiVbaEditor, VBA_EDITOR_EVENTS, defineVbaEditor, } from './editor/vba-editor.js';
/** Define every VBA element (idempotent; a no-op without a DOM). */
export declare function registerVbaElements(registry?: CustomElementRegistry): void;
