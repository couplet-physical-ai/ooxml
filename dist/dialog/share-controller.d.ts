import type { CollaborationOptions, CollaborationState, ShareFields } from 'ooxml-core/collab/light';
import { type OfficeUiShareDialog } from './share-dialog.js';
/** What the Share dialog needs from a product editor: its session, as `CollaborativeEditor` has it. */
export interface ShareDialogHost {
    state(): CollaborationState;
    /** Start or join; a rejection (or throw) is shown in the dialog. */
    start(options: CollaborationOptions): Promise<void> | void;
    stop(): void;
}
export interface ShareDialogSetup {
    /** Where the dialog element goes (the editor's shadow root or frame). */
    container: ParentNode;
    host: ShareDialogHost;
    /** A suggested session name starts with this (`doc`, `book`, `drawing`). */
    roomPrefix: string;
    /** The form's defaults each time the dialog opens: the user's name, the host's server. */
    defaults?: () => Partial<ShareFields>;
    /** The product's own line on what is shared, already translated. */
    note?: (locale: string | undefined) => string;
    locale?: () => string | undefined;
}
/** One product's Share dialog: open it, keep it in step with the session, translate it. */
export interface ShareDialogController {
    readonly element: OfficeUiShareDialog;
    /** Open it, on the join tab when `invitation` is a link or a session name. */
    open(invitation?: string): void;
    /** Re-read the session (call on `collaboration-change`). */
    refresh(): void;
    relocalize(): void;
    destroy(): void;
}
/**
 * Mount the shared `office-ui-share-dialog` for a product editor. Start and Join hand the dialog's
 * `CollaborationOptions` to `host.start` (the editor's `collaboration`), Stop calls `host.stop`,
 * and the dialog follows `host.state()` on every `refresh`. Word, Excel and Visio all use it, so
 * their Share buttons share, join and invite the same way PowerPoint's does.
 */
export declare function attachShareDialog(setup: ShareDialogSetup): ShareDialogController;
