/**
 * notes-utils.ts: framework-agnostic pure helpers for the rich speaker-notes
 * editor, shared by the React, Vue, and Angular bindings.
 *
 * Ported from React's `viewer/components/notes/notes-utils.ts`. Pure TypeScript
 * (no DOM, no framework imports beyond the core `TextSegment` model), so each
 * binding consumes one copy: paragraph/segment conversions, plain-text seeding,
 * normalisation, and the cursor->paragraph index lookup used by list/indent
 * toolbar actions.
 *
 * NOTE: `escapeHtml` is exported for sibling notes modules but intentionally not
 * re-exported through the notes barrel: the shared `export/print-document`
 * module already exports a symbol of the same name.
 */
import type { TextSegment } from 'ooxml-core/pptx';
/** Paragraph metadata derived from segments. */
export interface NotesParagraph {
    segments: TextSegment[];
    bulletType: 'none' | 'bullet' | 'numbered';
    indentLevel: number;
}
/** Which editor surface is active. */
export type NotesEditorMode = 'rich' | 'plain';
/** Inline character-formatting commands handled via `document.execCommand`. */
export type NotesInlineCommand = 'bold' | 'italic' | 'underline' | 'strikeThrough';
export declare const DEBOUNCE_MS = 600;
export declare const EXPANDED_MAX_HEIGHT = 200;
export declare const PX_TO_PT = 0.75;
export declare const MAX_INDENT_LEVEL = 4;
export declare const INDENT_PX = 24;
export declare function escapeHtml(value: string): string;
export declare function createPlainNotesSegments(text: string): TextSegment[];
export declare function segmentsToPlainText(segments: TextSegment[]): string;
export declare function normalizeSegments(segments: TextSegment[]): TextSegment[];
export declare function parsePt(value: string | undefined): number | undefined;
export declare function segmentsToParagraphs(segments: TextSegment[]): NotesParagraph[];
export declare function paragraphsToSegments(paragraphs: NotesParagraph[]): TextSegment[];
export declare function getCurrentParagraphIndex(editorEl: HTMLElement, segments: TextSegment[]): number;
//# sourceMappingURL=notes-utils.d.ts.map