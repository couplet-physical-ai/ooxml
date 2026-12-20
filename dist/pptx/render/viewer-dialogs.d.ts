import { type MessageDialogHost } from '../../dialog/message-dialogs.js';
import type { Translator } from '../i18n/translator.js';
import type { ViewerOptions } from './options/viewer-options.js';
/**
 * The in-app dialogs every PowerPoint binding uses instead of the browser's `alert`, `confirm`
 * and `prompt`. Each takes the binding's translator (`t`) and the element the dialog should theme
 * from (its viewer root); all strings are the shared `pptx.*` keys, so the five bindings ask the
 * same questions in the same words.
 */
export interface ViewerDialogContext {
    t: Translator;
    /** Viewer root (or any node inside it): the dialog mounts where the host's tokens apply. */
    host?: MessageDialogHost;
}
/** The Trust Center question before an external link opens. Resolves true to follow it. */
export declare function confirmExternalHyperlinkDialog(url: string, { t, host }: ViewerDialogContext): Promise<boolean>;
/**
 * Open an external link, first asking when Options > Trust Center says to. The question is
 * asynchronous, so the click that started it must already have been cancelled (a link's default
 * navigation is not enough); the link opens only after the user agrees.
 */
export declare function openExternalHyperlinkConfirmed(options: ViewerOptions, url: string, context: ViewerDialogContext): Promise<boolean>;
/** A destructive confirmation (delete, clear): the confirm button reads "Delete" and is red. */
export declare function confirmDeleteDialog(message: string, { t, host }: ViewerDialogContext): Promise<boolean>;
/** A plain confirmation whose confirm button reads "OK". */
export declare function confirmActionDialog(message: string, { t, host }: ViewerDialogContext): Promise<boolean>;
/** Ask for a name. Resolves the entered text, or null when the user cancels. */
export declare function promptNameDialog(message: string, defaultValue: string, { t, host }: ViewerDialogContext): Promise<string | null>;
/** Report a failed action; resolves when the user dismisses it. */
export declare function alertNoticeDialog(message: string, { t, host }: ViewerDialogContext): Promise<void>;
//# sourceMappingURL=viewer-dialogs.d.ts.map