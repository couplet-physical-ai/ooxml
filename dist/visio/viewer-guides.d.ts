import { type VisioPage } from 'ooxml-core/visio';
import { type VisioResizeSizeMatch, type VisioResizeSnapOptions, type VisioSnapGrid, type VisioSnapResult, type VisioPagePoint } from 'ooxml-core/visio/ui';
import type { ViewerController, ViewerState } from './controller.js';
/**
 * View > Guides and View > Dynamic Grid. Guides are the page's `Type="Guide"` shapes, drawn as
 * dashed lines when Guides is on: drag from the top ruler for a horizontal guide or the left
 * ruler for a vertical one, drag a guide to move it, click it and press Delete to remove it.
 * Each is one source edit. Moving shapes snaps to shown guides and, with Dynamic Grid, to other
 * shapes' edges and centres, showing alignment hints while dragging.
 */
export declare class ViewerGuides {
    #private;
    private readonly root;
    private readonly viewport;
    private readonly rulers;
    private readonly controller;
    private readonly announce;
    constructor(root: ShadowRoot, viewport: HTMLElement, rulers: HTMLElement, controller: ViewerController, announce: (message: string) => void);
    get shown(): boolean;
    toggleGuides(): void;
    toggleDynamicGrid(): void;
    /**
     * Snap a shape drag; draws alignment hints. `grid` is the Snap to Grid step in page inches (0
     * to omit grid snapping). Grid visibility is independent. Unchanged when no snapping is active.
     */
    snap(page: VisioPage, ids: readonly string[], delta: VisioPagePoint, grid?: number | VisioSnapGrid, axis?: 'x' | 'y'): VisioPagePoint;
    /**
     * The snapping a resize drag uses (Dynamic Grid and shown guides, with the same threshold as a
     * move), or undefined when none of it is on. Snap & Glue switched off leaves it undefined too.
     */
    resizeSnapSettings(): VisioResizeSnapOptions | undefined;
    /** Draws a resize's alignment lines and size-match outlines, replacing the earlier hints. */
    resizeHints(page: VisioPage, lines: VisioSnapResult['lines'], matches: readonly VisioResizeSizeMatch[]): void;
    clearHints(): void;
    wire(): () => void;
    render(state: ViewerState): void;
}
