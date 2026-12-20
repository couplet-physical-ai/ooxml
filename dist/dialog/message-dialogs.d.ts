import { type OfficeMessageDialogResult, type OfficeMessageDialogTone } from './message-dialog.js';
/**
 * Where to mount a dialog so it inherits the host's tokens: an element (the dialog goes into its own
 * shadow root when it has one, else to its nearest `[data-office-theme]` ancestor, else to the shadow
 * root or document it lives in), a
 * shadow root, or a document. Omit it to use the page's `document.body`.
 */
export type MessageDialogHost = Node | null | undefined;
export interface MessageDialogOptions {
    /** Translated heading; also the dialog's accessible name. */
    title: string;
    /** Translated body text; newlines are kept. */
    message: string;
    /** Translated name of the confirm button (English "OK" by default). */
    confirmLabel?: string;
    /** Translated name of the Cancel button (English "Cancel" by default). */
    cancelLabel?: string;
    /** `danger` styles the confirm button as destructive and focuses Cancel first. */
    tone?: OfficeMessageDialogTone;
    /** Where to mount; see {@link MessageDialogHost}. */
    host?: MessageDialogHost;
    /** Closes the dialog, or skips it if queued, when the calling operation ends. */
    signal?: AbortSignal;
}
export interface PromptDialogOptions extends MessageDialogOptions {
    /** Use a masked input and omit its contents from the dialog result event. */
    password?: boolean;
    /** Translated caption above the input (also its accessible name). */
    label?: string;
    defaultValue?: string;
    placeholder?: string;
}
/**
 * One dialog waiting its turn: the tag to create, how to fill it in, and where its result goes.
 * Every promise API that shows a message-style dialog (these and the VBA MsgBox and InputBox) goes
 * through one queue, so only one such dialog is ever open and each shows in call order.
 */
export interface QueuedMessageDialog<R> {
    /** A registered tag whose class extends `OfficeUiMessageDialog` (its `resultEvent` is read). */
    tag: string;
    /** Defines `tag`; called before the element is created. */
    define(): void;
    host?: MessageDialogHost;
    /** Fill in the created element before it is connected. */
    configure(dialog: HTMLElement): void;
    /** The answer for the element's result event detail. */
    result(detail: OfficeMessageDialogResult): R;
    /** The answer when there is no DOM to show the dialog in. */
    fallback: R;
    signal?: AbortSignal;
}
/**
 * Show a message-style dialog after the ones already queued and resolve with its answer. Products
 * use the typed helpers (`confirmDialog`, `showVbaMsgBox`...); this is what they share.
 */
export declare function queueMessageDialog<R>(request: QueuedMessageDialog<R>): Promise<R>;
/**
 * Ask a yes/no question in an in-app dialog. Resolves `true` for the confirm button or Enter and
 * `false` for Cancel, Escape, the backdrop, or when there is no DOM. Calls made while a dialog is
 * open are queued and shown one after another in call order, so every promise resolves exactly once.
 */
export declare function confirmDialog(options: MessageDialogOptions): Promise<boolean>;
/** Ask for a line of text. Resolves the text on confirm (not trimmed) or `null` when cancelled. */
export declare function promptDialog(options: PromptDialogOptions): Promise<string | null>;
/** Tell the user something; resolves when it is dismissed (button, Enter, Escape or backdrop). */
export declare function alertDialog(options: MessageDialogOptions): Promise<void>;
