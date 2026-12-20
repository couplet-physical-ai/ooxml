import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
/** Word's built-in caption labels; the SEQ identifier is the English label. */
export declare const CAPTION_LABELS: readonly ['Figure', 'Table', 'Equation'];
export type CaptionLabel = (typeof CAPTION_LABELS)[number];
export declare const seqInstruction: (label: string) => string;
/** The label a text node's field numbers (`Figure` for `SEQ Figure ...`), or undefined. */
export declare function seqLabelOf(node: ProseMirrorNode): string | undefined;
/**
 * Renumbers every `SEQ label` field in document order from 1, as Word's Update Field does, so a
 * caption inserted in the middle shifts the ones after it. Returns the transaction for chaining.
 */
export declare function renumberCaptions(tr: Transaction, label: string): Transaction;
export interface CaptionOptions {
    /** Label identifier, e.g. `Figure`. */
    label: string;
    /** The label as shown in the document language, e.g. `Abbildung`. */
    labelText: string;
    /** Text after the number (`Figure 1: text`). */
    text: string;
    position: 'above' | 'below';
    /** The document's Caption style id, if it has one. */
    style?: string;
}
/**
 * Insert > Caption: a paragraph "Label N" (N is a `SEQ` field) with optional text, placed above
 * or below the block holding the selection, then every caption of that label is renumbered.
 * Without a Caption style the text is italic. Returns false for a read-only view.
 */
export declare function insertCaption(view: EditorView, options: CaptionOptions): boolean;
