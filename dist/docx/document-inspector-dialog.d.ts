import { type DocumentModel, type InspectionCategory, type InspectionFindingKind } from 'ooxml-core/docx';
import type { FormatDialog } from './font-dialog.js';
/** What the Document Inspector needs from the editor. */
export interface DocumentInspectorHost {
    model(): DocumentModel;
    /** Why Remove All is unavailable for `category`, or undefined when it can run. */
    blocked(category: InspectionCategory): 'readOnly' | 'protected' | undefined;
    /** Removes the category as one undoable step; false when nothing was removed. */
    remove(category: InspectionCategory): boolean;
    restoreFocus(): void;
}
/** Word's category names and descriptions, in English (translated by the dialog's localizer). */
export declare const CATEGORY_TEXT: Record<InspectionCategory, readonly [string, string]>;
export declare const FINDING_TEXT: Record<InspectionFindingKind, string>;
/** File > Info > Check for Issues > Inspect Document: choose categories, inspect, Remove All. */
export declare function createDocumentInspectorDialog(host: DocumentInspectorHost): FormatDialog;
