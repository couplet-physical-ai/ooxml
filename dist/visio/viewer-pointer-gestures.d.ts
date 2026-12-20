import type { VisioPage } from 'ooxml-core/visio';
import { type VisioPagePoint } from 'ooxml-core/visio/ui';
import type { ViewerController, ViewerState } from './controller.js';
import type { ViewerZoomGesture } from './viewer-zoom-gesture.js';
/** Direct pointer movement and full-enclosure marquee; release is the only source edit. */
export declare class ViewerPointerGestures {
    #private;
    private readonly viewport;
    private readonly controller;
    private readonly options;
    constructor(viewport: HTMLElement, controller: ViewerController, options: {
        active(): boolean;
        announce(message: string): void;
        /** Guides and Dynamic Grid: adjust a drag delta and show alignment hints. */
        snap?(page: VisioPage, ids: readonly string[], delta: VisioPagePoint, axis?: 'x' | 'y'): VisioPagePoint;
        clearSnap?(): void;
    });
    /** The canvas's interactive zoom (pinch here; the viewer adds the wheel, slider and keys). */
    get zoom(): ViewerZoomGesture;
    render(state: ViewerState): void;
    wire(): () => void;
}
