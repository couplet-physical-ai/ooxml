import type { EditorView } from 'prosemirror-view';
import type { OfficeAddInSelection } from '../ribbon/add-in-runtime-settings.js';
export declare function insertedParagraphAttrs(attrs: Readonly<Record<string, unknown>>): Record<string, unknown>;
/** Resolves the editor's current view on every request, so a pane opened before it exists works. */
export declare function wordAddInSelection(current: () => EditorView | undefined): OfficeAddInSelection;
