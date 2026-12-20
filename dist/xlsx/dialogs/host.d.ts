import type { EditorContext } from 'ooxml-core/xlsx/ui';
/**
 * The dialog host: the element in the shadow root dialogs append their `office-ui-dialog` to, so
 * dialog code does not need to know the shell layout.
 */
export declare function dialogHost(ctx: EditorContext): HTMLElement;
