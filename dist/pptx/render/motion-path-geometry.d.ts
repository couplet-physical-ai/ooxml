/**
 * `motion-path-geometry`: turn an OOXML motion path into the things the
 * authoring UI needs - an SVG outline to draw over the canvas, the draggable
 * start/end handles, an edited path string after a drag, and the `@keyframes`
 * block that plays the motion.
 *
 * WHY this is separate from `animation-motion-path`: that module samples a path
 * into waypoints for the native-timeline playback engine and expresses them as
 * percentages of the element box. Authoring needs the *slide* space PowerPoint
 * actually stores (`@path` numbers are fractions of the slide, measured from
 * the element centre), plus the ability to write a modified path back out. Both
 * share the sampler; only this module knows about pixels and editing.
 *
 * @module render/motion-path-geometry
 */
/** A point in slide pixels. */
export interface MotionPixelPoint {
    x: number;
    y: number;
}
/** The canvas geometry a motion path is drawn against. */
export interface MotionPathFrame {
    /** Element centre in slide pixels: the path's origin. */
    originX: number;
    originY: number;
    /** Slide canvas size in pixels: the unit the path fractions scale by. */
    slideWidth: number;
    slideHeight: number;
}
/**
 * Sample the path into points expressed as slide fractions relative to the
 * element centre (the same space the path string uses).
 */
export declare function motionPathFractionPoints(path: string): MotionPixelPoint[];
/**
 * Build an SVG `d` attribute (slide pixels) tracing the motion the element will
 * make, so the canvas can draw the path where the shape will travel.
 */
export declare function motionPathToSvgD(path: string, frame: MotionPathFrame): string;
/** The path's final waypoint in slide pixels (the draggable end handle). */
export declare function motionPathEndPixel(path: string, frame: MotionPathFrame): MotionPixelPoint;
/** The path's final waypoint in slide fractions. */
export declare function motionPathEndFraction(path: string): MotionPixelPoint;
/**
 * Move the path's end point to `(x, y)` (slide fractions), returning a new path
 * string. The last drawn command's endpoint is rewritten; a bezier's control
 * handles shift with it so the curve keeps its shape instead of kinking.
 * Returns the input unchanged for closed or unparseable paths, which have no
 * meaningful free end.
 */
export declare function setMotionPathEnd(path: string, x: number, y: number): string;
/**
 * Shift every absolute coordinate by `(dx, dy)` slide fractions: the "drag the
 * whole path" gesture. Relative commands are deltas and stay untouched.
 */
export declare function translateMotionPath(path: string, dx: number, dy: number): string;
/** Whether a path can be edited by {@link setMotionPathEnd} / drag handles. */
export declare function isEditableMotionPath(path: string): boolean;
/**
 * Build the `@keyframes` block that plays a motion path.
 *
 * WHY pixels and not percentages: a CSS `translate(%)` resolves against the
 * ELEMENT's own box, while the path is a fraction of the SLIDE. A 25%-of-slide
 * move on a small shape would otherwise travel a fraction of the intended
 * distance, so the frame's slide size is baked in here.
 */
export declare function buildMotionPathKeyframes(args: {
    path: string;
    slideWidth: number;
    slideHeight: number;
    keyframeName: string;
}): {
    keyframeName: string;
    css: string;
} | undefined;
//# sourceMappingURL=motion-path-geometry.d.ts.map