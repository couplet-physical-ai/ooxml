import { type DocumentModel, type FieldPageLookup, type FormulaReferences, type Paragraph } from 'ooxml-core/docx';
import type { Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
/**
 * Word's Update Field for the whole body: every `SEQ` caption is renumbered, then `REF` results
 * follow their bookmarked paragraph and `PAGEREF` results take the page from `pageOf`. A REF that
 * pointed at a caption's label and number keeps showing the label; a longer result is treated as
 * the entire caption. With the document's `model`, DOCPROPERTY results follow its properties and
 * `STYLEREF` results take the nearest text in their style before the field, else after it, which
 * an empty paragraph in the style makes empty (the field stays, with its instruction, and a later
 * update fills it). Fields with other
 * switches or a missing bookmark or style are left as they are. One undoable step; returns
 * whether anything changed.
 */
export declare function updateFields(view: EditorView, pageOf: (id: string) => string | undefined, model?: DocumentModel, options?: FieldUpdateOptions): boolean;
/**
 * The refresh behind `updateFields`, applied to `tr` so other commands (a new caption) can include
 * it in their own undo step. Without `pageOf`, `PAGEREF` results are left alone: pages need a layout.
 * With `captionsOnly`, only references that quote a caption are refreshed.
 */
export declare function refreshFieldResults(tr: Transaction, pageOf?: (id: string) => string | undefined, captionsOnly?: boolean, model?: DocumentModel, options?: FieldUpdateOptions): Transaction;
/** What else an update gives fields, and which fields it updates. */
export interface FieldUpdateOptions {
    /** PAGE, NUMPAGES and SECTIONPAGES results, from a pagination of the document. */
    pages?: FieldPageLookup;
    /** DATE and TIME results: the time of the update. */
    now?: Date;
    /** Update only the fields whose results lie in these ranges (positions when called). */
    ranges?: readonly {
        from: number;
        to: number;
    }[];
    /** Formats the `\#` number pictures of formulas (the mail merge's `formatMergeNumber`). */
    numberPicture?: (value: number, picture: string) => string;
    /** FILENAME's result: the file's name as the host gave it. */
    fileName?: string;
    /** The table references of formulas (`loadFormulaTableReferences`). */
    tableReferences?: (blocks: readonly DocumentModel['blocks'][number][]) => (paragraph: Paragraph) => FormulaReferences | undefined;
}
