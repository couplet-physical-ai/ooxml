import type { NotesToolbarIntent, NotesToolbarViewState } from '../render/index.js';
export interface NotesToolbarView {
    bar: HTMLElement;
    popover: HTMLElement;
    render(state: NotesToolbarViewState): void;
    dispose(): void;
}
/** Build the toolbar DOM once; `render` only patches labels, state and visibility. */
export declare function createNotesToolbarView(doc: Document, emit: (intent: NotesToolbarIntent) => void): NotesToolbarView;
//# sourceMappingURL=notes-toolbar-view.d.ts.map