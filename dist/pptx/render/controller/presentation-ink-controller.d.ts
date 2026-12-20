/**
 * Slide-show ink (the pen, highlighter, eraser and laser pointer of the show toolbar) as a
 * headless controller: the armed tool, the two colours, the strokes drawn on each slide, the
 * stroke in progress, the laser dot, Ctrl+M's "show ink markup" and the popup toolbar's
 * auto-hide.
 *
 * Coordinates are the binding's own (slide pixels in most, unit square in vanilla); the
 * controller never converts them, only the eraser radius is in the same units
 * ({@link PresentationInkControllerOptions.eraserRadius}).
 *
 * Choices where the bindings had drifted:
 *
 *  - choosing the armed tool again disarms it ({@link PresentationInkController.toggleTool});
 *    {@link PresentationInkController.setTool} arms without toggling;
 *  - pen and highlighter keep separate colours; the highlighter is 14 wide at 0.4 opacity, the
 *    pen 2.5 wide and opaque;
 *  - a stroke needs two points; the eraser drops every stroke on the slide with a point within
 *    the radius;
 *  - "Erase all ink on slide" clears the current slide only, {@link PresentationInkController.clearAll}
 *    every slide;
 *  - leaving the show ({@link PresentationInkController.reset}) disarms the tool and hides the
 *    laser and toolbar but keeps the strokes for the keep-or-discard prompt.
 *
 * @module render/controller/presentation-ink-controller
 */
import type { PptxSlide } from 'ooxml-core/pptx';
import type { PresentationInkPoint, PresentationInkStroke, PresentationPointerTool } from '../presentation-session-types.js';
import type { PptxController } from './controller.js';
/** One slide-show stroke: the shared session stroke plus its drawing opacity. */
export interface PresentationAnnotationStroke extends PresentationInkStroke {
    readonly opacity: number;
}
export interface PresentationInkState {
    readonly tool: PresentationPointerTool;
    readonly penColor: string;
    readonly highlighterColor: string;
    /** The slide strokes are drawn on and erased from. */
    readonly slideIndex: number;
    /** Finished strokes on every slide, in drawing order. */
    readonly strokes: readonly PresentationAnnotationStroke[];
    /** The stroke being drawn, or null. */
    readonly current: PresentationAnnotationStroke | null;
    /** The laser dot, or null when hidden. */
    readonly laser: PresentationInkPoint | null;
    /** Ctrl+M: whether ink is drawn. Hiding keeps the strokes. */
    readonly markupVisible: boolean;
    /** The popup show toolbar is revealed. */
    readonly toolbarVisible: boolean;
}
/** Timeout seam; defaults to the global `setTimeout` / `clearTimeout`. */
export interface PresentationInkTimers {
    setTimeout(handler: () => void, ms: number): unknown;
    clearTimeout(id: unknown): void;
}
export interface PresentationInkControllerOptions {
    /** Eraser hit radius in stroke coordinates; defaults to 16. */
    eraserRadius?: number;
    /** How long the popup toolbar stays after the last reveal; defaults to 3000 ms. */
    toolbarHideMs?: number;
    timers?: PresentationInkTimers;
    /** Stroke id factory; defaults to a per-controller sequence. */
    createId?(): string;
}
export interface PresentationInkController extends PptxController<PresentationInkState> {
    /** Arm `tool`, or disarm it when it is already armed. */
    toggleTool(tool: PresentationPointerTool): void;
    /** Arm `tool` (no toggle). */
    setTool(tool: PresentationPointerTool): void;
    setPenColor(color: string): void;
    setHighlighterColor(color: string): void;
    /** The show moved to `slideIndex`; a stroke in progress is dropped. */
    setSlide(slideIndex: number): void;
    /** Pointer down: starts a stroke (pen, highlighter), erases (eraser) or moves the laser. */
    pointerDown(point: PresentationInkPoint): void;
    /** Pointer move: extends the stroke, keeps erasing or moves the laser. */
    pointerMove(point: PresentationInkPoint): void;
    /** Pointer up or cancel: commits the stroke and ends an erase. */
    pointerUp(): void;
    /** The pointer left the stage: hides the laser. */
    pointerLeave(): void;
    /** Erase at `point` regardless of a gesture (eraser armed only). */
    eraseAt(point: PresentationInkPoint): void;
    /** Clear the current slide's strokes. */
    clearSlide(): void;
    /** Clear every slide's strokes. */
    clearAll(): void;
    /** Replace every stroke (a presenter snapshot arriving, a restored session). */
    setStrokes(strokes: readonly PresentationInkStroke[]): void;
    setMarkupVisible(visible: boolean): void;
    /** Show the popup toolbar and hide it after the configured delay. */
    revealToolbar(): void;
    setToolbarVisible(visible: boolean): void;
    /** Leave the show: disarm, hide laser and toolbar, keep the strokes. */
    reset(): void;
    dispose(): void;
}
export declare const PRESENTATION_PEN_WIDTH = 2.5;
export declare const PRESENTATION_HIGHLIGHTER_WIDTH = 14;
export declare const PRESENTATION_HIGHLIGHTER_OPACITY = 0.4;
export declare const PRESENTATION_ERASER_RADIUS = 16;
/** The defaults of the show toolbar's palettes (`PEN_COLORS[0]`, `HIGHLIGHTER_COLORS[0]`). */
export declare const PRESENTATION_PEN_COLOR = "#ff0000";
export declare const PRESENTATION_HIGHLIGHTER_COLOR = "#ffff00";
/** The strokes drawn on `slideIndex`. */
export declare function presentationInkOnSlide(state: PresentationInkState, slideIndex?: number): PresentationAnnotationStroke[];
/** The strokes grouped by slide (for the keep-or-discard prompt). */
export declare function presentationInkBySlide(state: PresentationInkState): Map<number, PresentationAnnotationStroke[]>;
/** How many slides carry ink. */
export declare function presentationInkSlideCount(state: PresentationInkState): number;
/**
 * Append the strokes to their slides as ink elements ("Keep" in the exit prompt). `scale`
 * maps stroke coordinates to slide pixels (vanilla's unit-square strokes pass the canvas
 * size). Returns `slides` itself when nothing was added.
 */
export declare function applyPresentationInk(slides: readonly PptxSlide[], strokes: readonly PresentationInkStroke[], scale?: {
    width: number;
    height: number;
}): readonly PptxSlide[];
/** Create the slide-show ink controller. */
export declare function createPresentationInkController(options?: PresentationInkControllerOptions): PresentationInkController;
//# sourceMappingURL=presentation-ink-controller.d.ts.map