import type { VisioDocument, VisioPage } from 'ooxml-core/visio';
import type { ViewerController, ViewerState } from './controller.js';
/** Visio presents foreground pages only; background pages appear under the pages using them. */
export declare function presentationPages(document: VisioDocument | null | undefined): VisioPage[];
/** The chrome-free presentation surface: a stage, a page indicator and previous/next/exit. */
export declare function createPresentation(doc: Document): HTMLElement;
/**
 * Visio's Presentation Mode (F5): the current foreground page fitted to the screen on a dark
 * backdrop, read only, one page at a time. It renders its own copy of each page, so the drawing
 * window's page, zoom and selection are never touched and are exactly as before on exit. The
 * Fullscreen API is used when the browser allows it; otherwise the overlay covers the window.
 */
export declare class ViewerPresentation {
    #private;
    private readonly root;
    private readonly controller;
    readonly overlay: HTMLElement;
    constructor(root: ShadowRoot, controller: ViewerController);
    get active(): boolean;
    /** 0-based position among the foreground pages, while presenting. */
    get index(): number;
    start(): void;
    exit(): void;
    /** Move to a 0-based foreground page, clamped. */
    go(index: number): void;
    wire(): () => void;
    /** Sync the entry points and, while presenting, the shown page with the controller state. */
    render(state: ViewerState): void;
}
