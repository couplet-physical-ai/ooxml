import type { EditorView } from 'prosemirror-view';
import type { DrawState } from '../ink/draw-state.js';
import { type EditorLocale } from './localization.js';
export interface DocxDrawHost {
    view(): EditorView | undefined;
    state: DrawState;
    /** The scrolling `.dve-canvas` that holds the pages. */
    scroller(): HTMLElement | undefined;
    pages(): HTMLElement | undefined;
    /** True while the pages can take ink (Print Layout, editable body). */
    active(): boolean;
    locale(): EditorLocale;
    reportError(error: Error): void;
    refresh(): void;
}
export declare class DocxDrawController {
    #private;
    constructor(host: DocxDrawHost);
    /** Places the canvas over the pages and follows the Draw tab's tool and pen. */
    sync(): void;
    /** Lasso selection or the selected ink, for Ink to Shape. */
    hasSelection(): boolean;
    /** Whether any ink is on the laid-out pages, for Ink Replay. */
    hasInk(): boolean;
    get replaying(): boolean;
    clearLasso(): void;
    /** Ink to Shape: each recognised selection becomes a shape outlined in the ink's colour. */
    inkToShape(): void;
    /** Ink Replay: redraws the ink on the pages in the order it was drawn; again stops it. */
    replay(): void;
    stopReplay(): void;
    reset(): void;
    destroy(): void;
}
