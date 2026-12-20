import { type DocumentProtection } from 'ooxml-core/docx';
import type { EditorView } from 'prosemirror-view';
import type { FormatDialog } from './font-dialog.js';
export interface RestrictEditingHost {
    view(): EditorView | undefined;
    protection(): DocumentProtection | undefined;
    /** Stores the protection in the document (undefined stops it) and redraws what depends on it. */
    apply(protection: DocumentProtection | undefined): void;
    /** The review author, whose exceptions count. */
    user(): string;
    highlight(): boolean;
    setHighlight(on: boolean): void;
}
export declare function createRestrictEditingPane(host: RestrictEditingHost): FormatDialog;
