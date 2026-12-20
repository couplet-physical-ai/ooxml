import type { SectionProperties } from 'ooxml-core/docx';
import type { FormatDialog } from './font-dialog.js';
import { type PageSetupValues } from 'ooxml-core/docx';
export interface PageSetupHost {
    /** The section holding the selection, or undefined when there is none to edit. */
    section(): SectionProperties | undefined;
    canEdit(): boolean;
    apply(values: PageSetupValues): void;
    restoreFocus(): void;
}
/** Word's Page Setup dialog: margins, gutter, header and footer distances, orientation and paper. */
export declare function createPageSetupDialog(host: PageSetupHost): FormatDialog;
