import type { TextRun } from 'ooxml-core/docx';
import { type NoteNumberLookup } from 'ooxml-core/docx/ui';
export { appendInlineNode } from 'ooxml-core/docx/ui';
export type { NoteNumberLookup } from 'ooxml-core/docx/ui';
export declare const runToInlineNodes: (run: TextRun, noteNumber?: NoteNumberLookup) => import("prosemirror-model").Node[];
