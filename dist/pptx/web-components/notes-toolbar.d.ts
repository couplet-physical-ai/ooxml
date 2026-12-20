import type { NotesToolbarIntent, NotesToolbarViewState } from '../render/index.js';
export type NotesToolbarRequestEvent = CustomEvent<NotesToolbarIntent>;
export interface PptxUiNotesToolbarElement extends HTMLElement {
    state: NotesToolbarViewState;
}
declare global {
    interface HTMLElementTagNameMap {
        'pptx-ui-notes-toolbar': PptxUiNotesToolbarElement;
    }
}
/**
 * Controlled speaker-notes formatting toolbar. Hosts supply state and own every
 * effect (the contenteditable editor, selection edits, printing, history);
 * user activation emits one bubbling, composed `notes-request` event. The link
 * popover lives inside the element and emits a single `link` intent on submit.
 */
export declare function definePptxNotesToolbar(registry: CustomElementRegistry): void;
//# sourceMappingURL=notes-toolbar.d.ts.map