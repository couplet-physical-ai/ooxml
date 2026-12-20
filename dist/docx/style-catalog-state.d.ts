import type { DocumentModel } from 'ooxml-core/docx';
import type { Node } from 'prosemirror-model';
/** Catalog changes are root attributes so undo and redo restore the whole edit atomically. */
export declare function withStyleCatalogs(model: DocumentModel, doc: Node): DocumentModel;
