import { type DocumentModel } from 'ooxml-core/docx';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
export type GoToKind = 'heading' | 'bookmark' | 'table' | 'graphic';
export interface GoToTarget {
    label: string;
    /** Document position to select: a text position, or a node position for a picture. */
    pos: number;
    /** Set when the target is a picture (an inline atom that gets a node selection). */
    node?: boolean;
    /** The end of a range to select (a bookmark), when the target is one. */
    to?: number;
}
/**
 * Everything Word's Go To can jump to that this editor models: headings (by style), bookmarks,
 * tables and pictures, in document order. Going to a bookmark selects it, as in Word.
 */
export declare function goToTargets(doc: ProseMirrorNode, model: DocumentModel, kind: GoToKind): GoToTarget[];
/** Selects `target` and scrolls it into view. Returns false when the position no longer exists. */
export declare function goToTarget(view: EditorView, target: GoToTarget): boolean;
/**
 * Word's Select > Select Objects: selects the next picture after the selection, wrapping to the
 * first one. Returns false when the document has no pictures.
 */
export declare function selectNextObject(view: EditorView): boolean;
