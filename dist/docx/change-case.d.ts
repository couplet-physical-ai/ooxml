import type { EditorView } from 'prosemirror-view';
import { type CaseMode } from 'ooxml-core/docx';
export type { CaseMode } from 'ooxml-core/docx';
/** Rewrites the case of the selected text, keeping each run's marks. Returns false when nothing changed. */
export declare function changeCase(view: EditorView, mode: CaseMode): boolean;
