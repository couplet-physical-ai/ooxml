import type { EditorView } from 'prosemirror-view';
/** Loads the Word selection bridge; it looks up the current view on each request, not now. */
export declare function loadWordAddInSelection(current: () => EditorView | undefined): Promise<import("../index.js").OfficeAddInSelection>;
