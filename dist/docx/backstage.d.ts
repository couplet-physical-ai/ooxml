import { type BackstageHandlers } from './backstage-pages.js';
export type { BackstageHandlers } from './backstage-pages.js';
/** The File view's pages; `options` and `customize` open the Options dialog instead. */
export type BackstagePage = 'home' | 'info' | 'new' | 'open' | 'saveAs' | 'print' | 'export' | 'account' | 'options' | 'customize';
export interface Backstage {
    element: HTMLElement;
    /** File > Options: a dialog over the document, as PowerPoint and Visio show it. */
    optionsDialog: HTMLElement;
    open(page?: BackstagePage): void;
    close(): void;
    readonly isOpen: boolean;
    /** Retranslates the navigation after the editor locale changed, and redraws the open page. */
    relocalize(): void;
    /**
     * Re-applies the host customisation: hides the pages disabled capabilities remove, places
     * the host pages (`backstage.extraPages`) and delivers a fresh context to mounted ones.
     */
    refresh(): void;
    /** Tears the host pages down. */
    destroy(): void;
}
/**
 * Word's File view. Left: Back, Info, New, Open, Save and its siblings (Save As, Print, Export)
 * and Options; right: the selected page. Info shows properties and compatibility notes, Save As
 * takes a file name, Export offers PDF (through printing), DOCX and plain text, and Options sets
 * the editor's language, theme and review author.
 */
export declare function createBackstage(handlers: BackstageHandlers): Backstage;
