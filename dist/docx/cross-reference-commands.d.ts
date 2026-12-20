import { type DocumentModel } from 'ooxml-core/docx';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
export type ReferenceKind = 'heading' | 'bookmark' | 'figure' | 'table' | 'equation';
export type ReferenceContent = 'text' | 'page' | 'label';
export interface ReferenceTarget {
    /** What the list shows. */
    label: string;
    /** Position of the target paragraph. */
    pos: number;
    /** The paragraph's id, for page lookup. */
    id: string;
    /** The whole paragraph text. */
    text: string;
    /** For a caption: "Figure 3". */
    numbered?: string;
    /** An existing bookmark on the paragraph that the field can point at. */
    bookmark?: string;
}
/** Every paragraph of `kind`, in document order: headings, bookmarked paragraphs or captions. */
export declare function referenceTargets(doc: ProseMirrorNode, model: DocumentModel, kind: ReferenceKind): ReferenceTarget[];
/** A new hidden `_Ref` bookmark name, the kind Word makes for cross-references. */
export declare function newReferenceBookmark(existing: readonly string[]): string;
/**
 * Insert > Cross-reference: puts a `REF` (text or caption label and number) or `PAGEREF` field
 * at the selection, pointing at `target`. A paragraph without a bookmark gets a hidden `_Ref`
 * one in the same undoable step. `pageOf` supplies a page number for `page`. The result text is
 * computed now; it does not update when the target changes until the field is edited.
 */
export declare function insertCrossReference(view: EditorView, target: ReferenceTarget, content: ReferenceContent, pageOf: (id: string) => string | undefined): boolean;
