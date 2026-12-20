import type { BackstageHost } from './parts.js';
export type { BackstageHost, EditorOptions, CalculationMode, IterationSettings } from './parts.js';
export { participants, type ShareHost } from './pages-share.js';
export { compatibilityNotes, contentNotes, ENCRYPT_COMMAND, formatNotes } from './pages-info.js';
export { createTemplateWorkbook, TEMPLATES, type TemplateId } from 'ooxml-core/xlsx/ui';
/** The File view's pages; `options` and `customize` open the Options dialog instead. */
export type BackstagePage = 'info' | 'new' | 'open' | 'saveAs' | 'print' | 'share' | 'export' | 'account' | 'options' | 'customize';
export interface Backstage {
    readonly element: HTMLElement;
    open(page?: BackstagePage): void | Promise<void>;
    close(): void;
    readonly isOpen: boolean;
    /** Re-renders the open page (after a locale change). */
    relocalize(): void;
    /** Re-renders `page` when it is the one open (its state changed). */
    refresh(page: BackstagePage): void;
    /** Re-applies the host customisation: removed pages, host pages and their contexts. */
    applyCustomization(): void;
    /** Tears the host pages down. */
    destroy(): void;
}
export declare function createBackstage(host: BackstageHost): Backstage;
