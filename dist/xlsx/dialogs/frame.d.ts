import type { EditorContext } from 'ooxml-core/xlsx/ui';
export interface DialogSpec<T> {
    /** English heading (translated here). */
    heading: string;
    body: HTMLElement | HTMLElement[];
    /** English label of the confirm button; default `OK`. Null hides OK (a Close-only dialog). */
    okLabel?: string | null;
    cancelLabel?: string;
    /** Extra footer buttons, before Cancel / OK. */
    buttons?: HTMLButtonElement[];
    /** Validates and applies; return undefined to keep the dialog open. */
    submit?(): T | undefined | Promise<T | undefined>;
    /** Called once the dialog is in the document and open (set the initial focus here). */
    opened?(): void;
    /** Wider frame for tabbed dialogs. */
    wide?: boolean;
    /** `data-dialog` name, for tests and styling. */
    name: string;
}
export interface OpenDialog {
    element: HTMLElement;
    close(): void;
}
/** A plain footer / body button (`primary` gets the accent look). */
export declare function button(ctx: EditorContext, label: string, primary?: boolean): HTMLButtonElement;
/** Opens a dialog and resolves with its result (undefined when cancelled or closed). */
export declare function showDialog<T>(ctx: EditorContext, spec: DialogSpec<T>, handle?: (open: OpenDialog) => void): Promise<T | undefined>;
