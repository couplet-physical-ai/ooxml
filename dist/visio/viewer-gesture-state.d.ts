import type { VisioDocument, VisioPage } from 'ooxml-core/visio';
import { type VisioPagePoint } from 'ooxml-core/visio/ui';
import type { ViewerController, ViewerState } from './controller.js';
import type { createMovementPreview } from './viewer-movement-preview.js';
export interface Gesture {
    pointer: number;
    svg: SVGSVGElement;
    document: VisioDocument;
    page: VisioPage;
    selection: ViewerState['selectedShapes'];
    layers: ViewerState['layerVisibilityOverrides'];
    zoom: number;
    start: VisioPagePoint;
    clientX: number;
    clientY: number;
    started: boolean;
    additive: boolean;
    target?: {
        id: string;
        name: string;
        pageId: string;
    };
    preview?: ReturnType<typeof createMovementPreview>;
    marquee?: SVGRectElement;
    showOverlays?: () => void;
    touch: boolean;
    /** The shape was found within the finger's hit tolerance, not under it. */
    nearby: boolean;
    longPress?: number | undefined;
    /** Set once the finger has been held still; lifting it then opens the context menu. */
    held?: (() => void) | undefined;
}
/** The gesture still matches the document, page, selection, layers, zoom and editing state. */
export declare function gestureIsCurrent(drag: Gesture, state: ViewerState, active: boolean): boolean;
/**
 * Selects the dragged shape (as Visio does when an unselected shape is dragged) and reports
 * whether the resulting state is still the one the gesture intended.
 */
export declare function selectDragTarget(controller: ViewerController, drag: Gesture, active: boolean): boolean;
/** The dashed-free translucent rectangle a marquee drag draws on the paper. */
export declare function createMarqueeRect(svg: SVGSVGElement): SVGRectElement;
/** Builds the gesture for a pointerdown on `group` (a shape) or on empty paper (no group). */
export declare function createGesture(input: {
    event: PointerEvent;
    svg: SVGSVGElement;
    page: VisioPage;
    state: ViewerState;
    start: VisioPagePoint;
    touch: boolean;
    nearby: boolean;
    group: SVGGElement | null;
}): Gesture;
/** Selects what a finished marquee fully encloses, adding to the selection when additive. */
export declare function marqueeSelect(controller: ViewerController, drag: Gesture, point: VisioPagePoint): void;
