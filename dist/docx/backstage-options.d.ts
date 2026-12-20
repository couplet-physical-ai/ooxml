import { type WordProofingOptions } from './proofing-options.js';
import type { BackstageHandlers } from './backstage-pages.js';
export interface BackstageOptions extends Partial<WordProofingOptions> {
    locale: string;
    theme: string;
    author: string;
    showRuler?: boolean;
    showMarks?: boolean;
    /** Advanced > Show document content > Show bookmarks. */
    showBookmarks?: boolean;
    showThumbnails?: boolean;
    /** Display > Printing options: fields update before printing and PDF export. */
    updateFieldsBeforePrint?: boolean;
    /** Trust Center: download missing fonts (the host's value when it set one). */
    allowFontDownloads?: boolean;
    /** The host's `googleFonts` decides the toggle, which is then read-only. */
    fontDownloadsLocked?: boolean;
}
export type BackstageOptionKey = keyof BackstageOptions;
export interface WordOptions {
    readonly element: HTMLElement;
    /** Opens File > Options on a category (General when unset). */
    show(category?: string): void;
    /** Rebuilds the text after the display language changed. */
    relocalize(): void;
}
/**
 * The shared Options dialog filled with Word's settings. OK applies the edited values through
 * `handlers.setOption`; Customize Ribbon applies as it is edited and Cancel puts the ribbon back.
 */
export declare function createWordOptions(handlers: BackstageHandlers, t: (text: string) => string): WordOptions;
