import type { ViewerController, ViewerState } from './controller.js';
/** Fired on the viewport when a connector end drag starts or ends (see `viewer-line-endpoints`). */
export declare const CONNECTOR_END_DRAG_EVENT = "visio-connector-end-drag";
/** Marks the viewport while a connector end is dragged, so connection points show meanwhile. */
export declare function setConnectorEndDragging(viewport: HTMLElement, dragging: boolean): void;
export interface SelectedConnectionPoint {
    pageId: string;
    shapeId: string;
    index: number;
}
/**
 * View > Visual Aids > Connection Points (Visio's blue x markers, shown only while connecting) and Home > Tools > Connection
 * Point (Ctrl+Shift+1): a click on a local 2D shape adds a point there, a click on a point selects
 * it, and Delete removes the selected point. Edits go through the core and undo like any other.
 */
export declare class ViewerConnectionPoints {
    #private;
    private readonly viewport;
    private readonly controller;
    private readonly options;
    constructor(viewport: HTMLElement, controller: ViewerController, options: {
        active(): boolean;
        /** Other tools that show points while they run (the Connector tool). */
        showing(): boolean;
        announce(message: string): void;
    });
    get visible(): boolean;
    get selected(): SelectedConnectionPoint | undefined;
    toggle(): void;
    /** Draw the markers in the page's SVG; markers are presentation only and never exported. */
    render(state: ViewerState): void;
    wire(): () => void;
    /** Remove the selected point; returns false when no point is selected. */
    deleteSelected(): boolean;
}
