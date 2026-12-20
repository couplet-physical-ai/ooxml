/**
 * notes-html.ts: framework-agnostic HTML <-> segment bridge for the rich
 * speaker-notes contentEditable editor, shared by every binding.
 *
 * Ported from React's `viewer/components/notes/notes-html.tsx` (the JSX
 * read-only renderer stays per binding; only the contentEditable serialise /
 * parse pair is portable). `segmentsToEditorHtml` builds the innerHTML seeded
 * into the editor; `parseSegmentsFromRichEditor` walks the live DOM back into
 * `TextSegment[]` after each edit.
 */
import type { TextSegment } from 'ooxml-core/pptx';
export declare function parseSegmentsFromRichEditor(root: HTMLElement): TextSegment[];
export declare function segmentsToEditorHtml(segments: TextSegment[]): string;
//# sourceMappingURL=notes-html.d.ts.map