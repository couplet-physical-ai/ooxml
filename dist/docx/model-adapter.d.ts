import { EditorState, Transaction } from 'prosemirror-state';
import type { DocumentModel } from 'ooxml-core/docx';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
export declare function modelToDoc(model: DocumentModel): ProseMirrorNode;
export declare function docToModel(doc: ReturnType<typeof modelToDoc>, prior: DocumentModel, previousDoc?: ProseMirrorNode): DocumentModel;
export declare function assignMissingParagraphIds(state: EditorState, transactions?: readonly Transaction[]): Transaction | null;
