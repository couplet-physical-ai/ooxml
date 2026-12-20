import type { VisioDocument, VisioPage } from 'ooxml-core/visio';
import type { ViewerState } from './controller.js';
export interface HandleGestureSnapshot {
    pointer: number;
    svg: SVGSVGElement;
    page: VisioPage;
    document: VisioDocument;
    shapeId: string;
}
/** Cancel previews when source, page, selection, tool or editing availability changes. */
export declare function handleGestureIsCurrent(drag: HandleGestureSnapshot, state: ViewerState, active: boolean): boolean;
/** Shared capture, cancellation, Escape and post-release click ownership for geometry handles. */
export declare function wireHandleEvents(viewport: HTMLElement, callbacks: {
    pointer(): number | undefined;
    start(event: PointerEvent): void;
    move(event: PointerEvent): void;
    finish(event: PointerEvent): Promise<void>;
    cancel(): void;
    /** General shape drags leave ordinary below-threshold clicks unchanged. */
    shouldSuppressClick?(): boolean;
    consumeClick?(): boolean;
}): () => void;
