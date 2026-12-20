import { type Mark, type Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorState, Transaction } from 'prosemirror-state';
import { type ReplaceFormatPatch } from 'ooxml-core/docx';
import { type FindOptions, type ReplacementPart } from 'ooxml-core/docx/ui';
export interface DocumentMatch {
    readonly from: number;
    readonly to: number;
    readonly text: string;
    readonly groups: readonly string[];
}
export interface ReplacementTarget {
    readonly from: number;
    readonly to: number;
    /** A typing command at the active caret can carry explicit stored marks. */
    readonly insertionMarks?: readonly Mark[];
    readonly parts: readonly ReplacementPart[];
}
interface FindableText {
    readonly text: string;
    /** The document position where each character of `text` starts. */
    readonly from: readonly number[];
    /** The document position where each character of `text` ends. */
    readonly to: readonly number[];
}
/** The document's text with each character's position; objects and breaks stand for their codes. */
export declare function findableText(doc: ProseMirrorNode): FindableText;
/** Every match of the query (and/or `options.format`) in the document, in document order. */
export declare function findDocumentMatches(doc: ProseMirrorNode, query: string, options?: FindOptions): DocumentMatch[];
/**
 * One transaction that replaces every target. Targets are applied last first so the earlier
 * positions still hold. A replacement is spliced as an open slice of paragraphs, so a match that
 * spans paragraph marks joins them and a `^p` in the replacement splits them.
 */
export declare function replaceTargets(state: EditorState, targets: readonly ReplacementTarget[], replaceFormat?: ReplaceFormatPatch): Transaction;
export {};
