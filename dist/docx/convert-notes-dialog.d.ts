import type { NoteConversion } from 'ooxml-core/docx';
import type { FormatDialog } from './font-dialog.js';
export interface ConvertNotesHost {
    /** How many footnotes and endnotes the document has. */
    counts(): {
        footnotes: number;
        endnotes: number;
    };
    canEdit(): boolean;
    apply(conversion: NoteConversion): void;
    restoreFocus(): void;
}
/** Word's Convert Notes: every footnote to an endnote, every endnote to a footnote, or a swap. */
export declare function createConvertNotesDialog(host: ConvertNotesHost): FormatDialog;
