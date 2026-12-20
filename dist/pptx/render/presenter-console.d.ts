import type { PresentationInkPoint, PresentationInkStroke, PresentationPointerState, PresentationPointerTool, PresentationSnapshot, PresentationZoomState } from './presentation-session.js';
export declare const PRESENTER_ZOOM_MIN = 1;
export declare const PRESENTER_ZOOM_MAX = 4;
export declare const PRESENTER_ZOOM_STEP = 0.5;
export interface PresenterTimerState {
    elapsedMs: number;
    paused: boolean;
    lastStartedAt: number;
}
export declare function createPresenterTimer(now?: number): PresenterTimerState;
export declare function presenterElapsed(timer: PresenterTimerState, now?: number): number;
export declare function togglePresenterTimer(timer: PresenterTimerState, now?: number): PresenterTimerState;
export declare function resetPresenterTimer(now?: number): PresenterTimerState;
export declare function clampPresenterZoom(zoom: Partial<PresentationZoomState>): PresentationZoomState;
export declare function stepPresenterZoom(zoom: PresentationZoomState, direction: 1 | -1): PresentationZoomState;
export declare function createPresenterPointer(tool?: PresentationPointerTool, color?: string): PresentationPointerState;
/**
 * The snapshot patch that arms `tool` (`none` disarms), keeping the pointer's
 * position and colour; a snapshot with no pointer yet gets the default one.
 */
export declare function presenterPointerToolPatch(snapshot: PresentationSnapshot, tool: PresentationPointerTool): Pick<PresentationSnapshot, 'pointer'>;
export declare function movePresenterPointer(pointer: PresentationPointerState, x: number, y: number): PresentationPointerState;
export declare function appendPresentationInkPoint(stroke: PresentationInkStroke, point: PresentationInkPoint): PresentationInkStroke;
export declare function erasePresentationInkAt(strokes: readonly PresentationInkStroke[], slideIndex: number, point: PresentationInkPoint, radius?: number): PresentationInkStroke[];
/**
 * Merge a patch into a presentation snapshot.
 *
 * Returns `current` UNCHANGED when the patch conveys nothing new. Without that
 * guard the merge was a guaranteed re-render trigger in all five bindings: it
 * always allocated a fresh object and always bumped `sequence`, so no consumer
 * could ever bail out, however well memoised it was. That is what let a
 * once-a-second presenter tick re-render an entire idle editor (issue #145).
 *
 * `sequence` therefore only advances on a real change, which is also what makes
 * it meaningful: it now counts state transitions rather than merge calls.
 */
export declare function mergePresentationSnapshot(current: PresentationSnapshot, patch: Partial<PresentationSnapshot>): PresentationSnapshot;
export declare function presentationInkPath(points: readonly PresentationInkPoint[]): string;
//# sourceMappingURL=presenter-console.d.ts.map