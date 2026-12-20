import type { EditorView } from 'prosemirror-view';
import type { ContentControl } from 'ooxml-core/docx';
import type { FormatDialog } from './font-dialog.js';
/** List entries typed one per line keep the stored value of an entry whose text did not change. */
export declare function parseListEntries(text: string, existing?: ContentControl['items']): NonNullable<ContentControl['items']>;
/** Developer > Properties: the title, tag, locking and kind-specific settings of the selected control. */
export declare function createContentControlDialog(getView: () => EditorView | undefined): FormatDialog;
