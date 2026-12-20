import type { NotesToolbarTranslate } from '../render/index.js';
export interface LinkPopover {
    el: HTMLElement;
    readonly isOpen: boolean;
    setLabels(t: NotesToolbarTranslate): void;
    /** Open next to `anchor`, remembering the editor selection that the popover's inputs would clear. */
    open(anchor: HTMLElement): void;
    close(restoreFocus: boolean): void;
    dispose(): void;
}
/** The in-toolbar hyperlink form shared by every binding (replaces `window.prompt`). */
export declare function createLinkPopover(doc: Document, submit: (url: string, text: string) => void, closed: (restoreFocus: boolean) => void): LinkPopover;
//# sourceMappingURL=notes-toolbar-link.d.ts.map