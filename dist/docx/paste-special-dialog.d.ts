import type { EditorView } from 'prosemirror-view';
import { type ClipboardContents } from './context-menu-actions.js';
import type { FormatDialog } from './font-dialog.js';
import { type LocalizationKey } from './localization.js';
import { type PasteOption } from './paste-options.js';
/** The formats Paste Special offers for what the browser let the editor read. */
export declare function pasteSpecialFormats(contents: ClipboardContents): Array<{
    option: PasteOption | 'rtf';
    label: LocalizationKey;
}>;
export declare function createPasteSpecialDialog(viewOf: () => EditorView | undefined): FormatDialog;
