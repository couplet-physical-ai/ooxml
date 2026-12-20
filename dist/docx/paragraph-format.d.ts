import { type DocumentModel, type ParagraphFormatting } from 'ooxml-core/docx';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorState } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
export type Alignment = 'left' | 'center' | 'right' | 'justify';
export type Special = 'none' | 'firstLine' | 'hanging';
export type LineRule = 'single' | 'oneAndHalf' | 'double' | 'atLeast' | 'exactly' | 'multiple';
/** Everything Word's Paragraph dialog edits, in the units it shows (inches for indents, points for spacing). */
export interface ParagraphFormat {
    align: Alignment;
    leftInches: number;
    rightInches: number;
    special: Special;
    specialInches: number;
    beforePt: number;
    afterPt: number;
    lineRule: LineRule;
    /** Points for `atLeast` and `exactly`, a line multiple for `multiple`. */
    lineAt: number;
    contextualSpacing: boolean;
    widowControl: boolean;
    keepNext: boolean;
    keepLines: boolean;
    pageBreakBefore: boolean;
    suppressLineNumbers: boolean;
}
/** A selection's paragraph format, with `null` for a field that differs between paragraphs. */
export type ParagraphFormatState = {
    [K in keyof ParagraphFormat]: ParagraphFormat[K] | null;
};
type Attrs = Record<string, unknown>;
/** Direct paragraph attributes with the style chain and document defaults resolved beneath them. */
export declare function resolvedAttrs(attrs: Attrs, model: DocumentModel | undefined, tableParagraph?: ParagraphFormatting): Attrs;
export declare function paragraphFormatOf(attrs: Attrs): ParagraphFormat;
/** The selected paragraphs' format, with `null` where they disagree. */
export declare function readParagraphFormat(state: EditorState, model: DocumentModel | undefined): ParagraphFormatState;
/** Attribute changes for one paragraph. The indent side follows the paragraph's logical/physical attribute. */
export declare function paragraphAttrChanges(node: ProseMirrorNode, changes: Partial<ParagraphFormat>): Attrs;
/** Applies the fields present in `changes` to every selected paragraph as one undoable step. */
export declare function applyParagraphFormat(view: EditorView, changes: Partial<ParagraphFormat>): boolean;
export {};
