import type { VisioPage } from 'ooxml-core/visio';
import { type VisioResizeSizeMatch, type VisioResizeSnapOptions, type VisioSnapResult } from 'ooxml-core/visio/ui';
import type { ViewerController, ViewerState } from './controller.js';
/** Eight source-backed selection handles; saved content is never speculatively resized.
 * Like Visio, corners keep the proportions and Shift keeps them on every handle. */
export declare class ViewerResizeHandles {
    #private;
    private readonly viewport;
    private readonly controller;
    private readonly options;
    constructor(viewport: HTMLElement, controller: ViewerController, options: {
        active(): boolean;
        announce(message: string): void;
        /**
         * Dynamic Grid and Guides for a resize: `settings` is undefined when snapping is off,
         * `hint` draws the alignment lines and size matches, `clear` removes them.
         */
        snap?: {
            settings(): VisioResizeSnapOptions | undefined;
            hint(page: VisioPage, lines: VisioSnapResult['lines'], matches: VisioResizeSizeMatch[]): void;
            clear(): void;
        };
    });
    render(state: ViewerState): void;
    wire(): () => void;
}
