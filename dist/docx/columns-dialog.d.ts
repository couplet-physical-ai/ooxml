import { type SectionColumns, type SectionProperties } from 'ooxml-core/docx';
import type { FormatDialog } from './font-dialog.js';
export interface ColumnsHost {
    section(): SectionProperties | undefined;
    gutterAtTop?(): boolean | undefined;
    canEdit(): boolean;
    apply(columns: SectionColumns, footnoteColumns?: number): void;
    restoreFocus(): void;
}
/** Current-section column settings; width edits adjust the adjacent column as Word does. */
export declare function createColumnsDialog(host: ColumnsHost): FormatDialog;
