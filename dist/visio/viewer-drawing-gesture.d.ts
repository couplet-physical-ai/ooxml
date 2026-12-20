import type { VisioPage, VisioDocument } from 'ooxml-core/visio';
import { type VisioDrawingPoint, type VisioDrawingTool, type VisioPathTool } from 'ooxml-core/visio/ui';
import type { ViewerController, ViewerState } from './controller.js';
import type { ViewerCreationToken } from './creation-token.js';
export interface DrawingGesture {
    pointer: number;
    svg: SVGSVGElement;
    page: VisioPage;
    document: VisioDocument;
    start: VisioDrawingPoint;
    kind: VisioDrawingTool | VisioPathTool;
    /** Pointer samples of a Freeform, Pencil or Arc stroke, start first. */
    points: VisioDrawingPoint[];
    token: ViewerCreationToken;
    preview: SVGRectElement | SVGEllipseElement | SVGLineElement | SVGPathElement;
    sourceGeneration: number;
    selection: ViewerState['selectedShapes'];
    zoom: number;
    layers: ViewerState['layerVisibilityOverrides'];
}
/** One captured drawing intent. Core plans geometry; the DOM owns capture and a temporary frame. */
export declare class ViewerDrawingGesture {
    #private;
    private readonly viewport;
    private readonly controller;
    private readonly options;
    constructor(viewport: HTMLElement, controller: ViewerController, options: {
        tool(): VisioDrawingTool | VisioPathTool | undefined;
        finish(drag: DrawingGesture, end: VisioDrawingPoint): Promise<void>;
        existingShape?(event: PointerEvent): boolean;
        announce(message: string): void;
    });
    get drawing(): boolean;
    current(drag: DrawingGesture): boolean;
    render(_state: ViewerState): void;
    wire(): () => void;
    cancel(): void;
}
