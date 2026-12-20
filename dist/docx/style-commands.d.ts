import { type DocumentModel, type ParagraphFormatting, type RunFormatting, type StyleEdit } from 'ooxml-core/docx';
import type { Command } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
export declare function selectionStyle(view: EditorView, model: DocumentModel): {
    runFormatting: RunFormatting;
    paragraphFormatting: ParagraphFormatting;
    paragraphId: string | undefined;
    characterId: string;
    tableId: string;
};
export declare function commitStyleEdit(view: EditorView, model: DocumentModel, edit: StyleEdit): boolean;
/** At the end of a paragraph, Enter uses the following style defined by its style. */
export declare function splitWithFollowingStyle(getModel: () => DocumentModel): Command;
