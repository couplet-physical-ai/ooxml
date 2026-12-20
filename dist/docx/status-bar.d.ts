import { type DocumentView } from './document-views.js';
export interface StatusBarHandlers {
    setViewMode(mode: DocumentView): void;
    setZoom(percent: number): void;
    showCompatibilityNotes(): void;
    showWordCount(anchor: HTMLButtonElement): void;
}
export interface StatusBar {
    element: HTMLElement;
    setPageAndWords(page: string, words: string): void;
    setLanguage(language: string): void;
    setNoteCount(count: number): void;
    /** False while the File tab is hidden: the notes button opens File > Info, so it goes too. */
    setNotesAvailable(available: boolean): void;
    setViewMode(mode: DocumentView): void;
    setZoom(percent: number): void;
    /** Redraws every label after the editor locale changed. */
    relocalize(): void;
}
export declare const ZOOM_MIN = 25;
export declare const ZOOM_MAX = 200;
/**
 * Word-style status bar: page/words/language on the left, views and zoom on the right. The shared
 * `office-ui-status-bar` draws it from translated state and `office-ui-zoom-slider` supplies the zoom
 * controls; this module only holds the model and routes the activations to the editor.
 */
export declare function createStatusBar(handlers: StatusBarHandlers): StatusBar;
