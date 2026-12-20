/**
 * notes-editor.ts: framework-agnostic DOM command helpers for the rich
 * speaker-notes contentEditable editor, shared by every binding.
 *
 * These wrap the pure paragraph/segment maths in `notes-utils` with the small
 * amount of (framework-neutral) DOM work the toolbar actions need: reading the
 * live editor back into segments, applying a list/indent command at the caret,
 * and inserting a hyperlink at the current selection. The binding owns the
 * editor element ref, the debounce, and the reactive state; it calls these to
 * compute the next segments + plain text without duplicating the logic.
 */
import type { PptxSlide, PptxTextStyleLevels, TextSegment } from 'ooxml-core/pptx';
import type { NotesInlineCommand } from './notes-utils.js';
/** A computed editor snapshot: the segment model plus its plain-text form. */
export interface NotesEditState {
    segments: TextSegment[];
    text: string;
}
/** Paragraph-level toolbar commands. */
export type NotesParagraphCommand = 'bullet' | 'numbered' | 'indent' | 'outdent';
/**
 * The segments to seed an editor for a slide: prefer the slide's rich
 * `notesSegments` (populated on load from the .pptx), else derive plain
 * segments from the `notes` string.
 *
 * @param notesStyle The deck's notes master `<p:notesStyle>` (`PptxData.
 *   notesMaster.notesStyle`), when the caller has it. Its level-0 (and
 *   `a:defPPr` fallback) font/colour/indent defaults are applied to any
 *   segment that does not already carry an explicit value for that field, so
 *   an authored deck's notes-text defaults reach the editor instead of being
 *   silently replaced by a hardcoded look. Omitted entirely when absent, so
 *   existing callers and decks with no `<p:notesStyle>` are unaffected.
 */
export declare function resolveNotesSegments(slide: PptxSlide | undefined, notesStyle?: PptxTextStyleLevels): TextSegment[];
/**
 * Whether the rich editor should be the default surface. Rich on desktop;
 * plain `<textarea>` on a mobile viewport so the on-screen keyboard and caret
 * behave (the documented mobile-notes rationale). The user can still flip it
 * with the toolbar rich/plain toggle.
 */
export declare function defaultRichEnabled(): boolean;
/** Read the live contentEditable DOM back into a segment + plain-text snapshot. */
export declare function readEditorSegments(editorEl: HTMLElement): NotesEditState;
/**
 * Apply a paragraph-level command (bullet/numbered/indent/outdent) to the
 * paragraph under the caret and return the next segment + plain-text snapshot.
 */
export declare function applyParagraphCommand(editorEl: HTMLElement, segments: TextSegment[], command: NotesParagraphCommand): NotesEditState;
/** Apply an inline character-format command to the current selection. */
export declare function applyInlineCommand(command: NotesInlineCommand): void;
/** Normalise a user-entered link URL: bare hosts get an `https://` scheme. */
export declare function normalizeNotesLinkUrl(url: string): string;
/**
 * Insert a hyperlink anchor at the current selection inside the editor.
 * Mirrors React's `handleInsertLink`: the caller has already normalised the URL
 * and focused the editor; this performs the range mutation.
 */
export declare function insertHyperlinkAtSelection(url: string, displayText: string): void;
/**
 * Handle a click on an anchor inside the editor: a plain click edits text, a
 * Ctrl/Cmd+click opens the link through the scheme-allowlisted `safeOpenUrl`
 * so `javascript:` / `data:` hrefs in untrusted notes cannot execute.
 */
export declare function handleEditorAnchorClick(target: EventTarget | null, withModifier: boolean): boolean;
//# sourceMappingURL=notes-editor.d.ts.map