import { type EditorLocale } from './localization.js';
/**
 * The frame every format dialog shares: the shared modal `office-ui-dialog` (focus trap, Escape,
 * backdrop, heading, return of focus). The dialog's fields are its light-DOM children, styled by
 * the editor, and its buttons go in `dialogActions`. `title` is the English heading; it is
 * translated by `localizeDialog`.
 */
export declare function createDialogShell(title: string, className: string): HTMLElement;
/** The action row, placed in the dialog's footer slot. */
export declare function dialogActions(...buttons: HTMLElement[]): HTMLDivElement;
export declare const isDialogOpen: (element: HTMLElement) => boolean;
export declare function setDialogOpen(element: HTMLElement, open: boolean): void;
/**
 * Runs `onDismiss` when the user closes the dialog with Escape, the close button or the backdrop,
 * so the dialog can clean up the way its own Cancel button does.
 */
export declare function onDialogDismiss(element: HTMLElement, onDismiss: () => void): void;
/** Translates the dialog's fields (light DOM) and its heading. */
export declare function localizeDialog(element: HTMLElement, locale: EditorLocale): void;
