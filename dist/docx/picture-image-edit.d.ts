import type { DocumentModel } from 'ooxml-core/docx';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorState, Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { type EditorLocale } from './localization.js';
/** A picture in a document, by node and position: one node object can stand in several places. */
export interface PictureTarget {
    node: ProseMirrorNode;
    pos: number;
}
/** Why an edit was refused: the document's protection, or else a locked control. */
export declare function refusalReason(protection: DocumentModel['protection'], locale: EditorLocale): string;
/** Whether the image of `node` can be replaced and saved, and the picture is not a deleted one. */
export declare function canReplaceImage(node: ProseMirrorNode): boolean;
/** The attributes of `node` that name the drawing it was read from, once its image changes. */
export declare const sourceAttrs: (node: ProseMirrorNode) => {
    sourcePartName?: string;
};
/** Whether the guards of the editor (protection, editable ranges, locked controls) let `tr` in. */
export declare const letsThrough: (state: EditorState, tr: Transaction) => boolean;
/** Those of `targets` whose image the editor lets the user change, of the present document. */
export declare function editableTargets(state: EditorState, targets: readonly PictureTarget[]): PictureTarget[];
/** Where the picture at `target` of `before` is in `after`, or undefined when it is gone. */
export declare function locatePicture({ node, pos }: PictureTarget, before: ProseMirrorNode, after: ProseMirrorNode): number | undefined;
/** Says over the editor why the edit was refused. */
export declare function showRefusal(view: EditorView, protection: DocumentModel['protection'], locale: EditorLocale): Promise<void>;
