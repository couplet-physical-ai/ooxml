import type { PageBorders, SectionProperties } from 'ooxml-core/docx';
import type { FormatDialog } from './font-dialog.js';
export interface PageBordersHost {
    section(): SectionProperties | undefined;
    canEdit(): boolean;
    /** Replaces the current section's page borders; undefined removes them. */
    apply(borders: PageBorders | undefined): void;
    restoreFocus(): void;
}
/**
 * Word's Page Borders for the section holding the selection: the sides, one pen, where the lines
 * are measured from, and which pages show them. They print in Print Layout; the continuous editing
 * surface has no pages to put them on. Art borders are not offered, and a pen chosen here replaces an
 * imported art side with a plain line.
 */
export declare function createPageBordersDialog(host: PageBordersHost): FormatDialog;
