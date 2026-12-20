import type { confirmDialog } from '../dialog/message-dialogs.js';
import type { EditorCore } from './editor-core.js';
/**
 * The confirmation dialog, passed in by the editor that already loaded it, so this chunk does not
 * import the message dialogs a second way (which would split them out of the shared chunk).
 */
type Confirm = typeof confirmDialog;
/**
 * Word's bar over a signed document: it opens read-only, and Edit Anyway warns that editing
 * removes the signatures before it lets the user edit. Shown while the signature lock holds.
 */
export declare function syncSignedDocumentBar(core: EditorCore, confirm: Confirm): void;
/** Edit Anyway: after the user confirms, the signatures are removed and editing is allowed. */
export declare function editAnyway(core: EditorCore, confirm: Confirm): Promise<void>;
export {};
