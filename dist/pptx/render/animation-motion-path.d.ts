/**
 * `animation-motion-path`: parse an OOXML `p:animMotion/@path` string into a
 * dense list of waypoints (percentages of the element box) suitable for driving
 * a CSS `@keyframes translate()` animation.
 *
 * Unlike a naive parser that treats cubic-bezier `C` control points as literal
 * waypoints (which produces a jagged polyline through the control handles), this
 * module samples each `C` segment along the real bezier curve so the motion
 * stays smooth. `M`/`L` segments contribute their endpoints unchanged, and both
 * absolute (upper-case) and relative (lower-case) commands are supported.
 *
 * @module render/animation-motion-path
 */
/** A single sampled point on a motion path, in element-box percentage units. */
export interface MotionPoint {
    x: number;
    y: number;
}
/**
 * Parse a motion-path `d`-style string into dense waypoints scaled to element
 * box percentages (path coordinate `1.0` maps to `100%`). Cubic-bezier `C`
 * segments are sampled along the true curve rather than through their control
 * points. Returns an empty array for an unparseable path.
 */
export declare function parseMotionPathPoints(motionPath: string): MotionPoint[];
//# sourceMappingURL=animation-motion-path.d.ts.map