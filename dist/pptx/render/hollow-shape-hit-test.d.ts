/**
 * `hollow-shape-hit-test`: making an UNFILLED shape click-through.
 *
 * PowerPoint hit-tests an unfilled shape on its OUTLINE and its TEXT only: a
 * bare frame drawn over a chart is a border you can grab, not a pane that
 * swallows every click inside it. The web does not work that way - a
 * `background: transparent` box still hit-tests across its whole border box -
 * so a `<a:noFill/>` rectangle laid over other content stole every click meant
 * for what was underneath it, and those elements could only be selected by
 * moving the frame out of the way (issue #132 deck, slide 5, where a panel
 * frame sat over a bar chart and two text boxes).
 *
 * The fix mirrors `connector-hit-target`, which solves the same problem from the
 * other direction: the container goes `pointer-events: none` and a TRANSPARENT
 * stroke along the shape's own outline opts that outline back in with
 * `pointer-events: stroke`. `pointer-events` inherits, so a descendant
 * re-enabling itself under a `none` ancestor works by construction.
 *
 * Deliberately narrow: only a shape with NO text qualifies. An unfilled TEXT
 * box is also outline-only in PowerPoint, but its text must stay clickable and
 * that is a much larger behavioural change than the reported bug needs.
 *
 * @module render/hollow-shape-hit-test
 */
import type { PptxElement } from 'ooxml-core/pptx';
/**
 * Narrowest a hollow frame's outline hit band may be, in px.
 *
 * WHY a floor: a hairline frame is one or two px of ink, and a target that thin
 * cannot be hit with a mouse, never mind a finger. Matches the generosity
 * `connector-hit-target` already applies to a line.
 */
export declare const HOLLOW_HIT_MIN_WIDTH = 10;
/** Geometry and band width for a hollow shape's transparent outline target. */
export interface HollowHitOutline {
    /** SVG path data for the shape's own outline. */
    readonly d: string;
    /** Width of the transparent stroke painted along it (0 for a filled target). */
    readonly strokeWidth: number;
    /** The `fill` of the transparent target path (`transparent` hits its interior). */
    readonly fill: 'none' | 'transparent';
    /** The `stroke` of the target path. */
    readonly stroke: 'none' | 'transparent';
    /**
     * `stroke` for a frame (outline only); `fill` for a silhouette shape, whose
     * whole geometry (but not the rest of its box) is the click target.
     */
    readonly pointerEvents: 'stroke' | 'fill';
    /**
     * Scoped CSS a binding injects next to the target: the text of a text-bearing
     * silhouette shape stays hit-testable (and editable) under its click-through
     * container.
     */
    readonly textCss?: string;
}
/**
 * Whether PowerPoint would let a click fall THROUGH this shape's interior.
 *
 * True only for a shape that has no fill of any kind and carries no text, i.e.
 * a pure frame.
 *
 * @param element The element to test.
 * @returns `true` when the interior should not capture pointer events.
 */
export declare function isHollowShapeElement(element: PptxElement): boolean;
/**
 * Build the transparent outline hit target for a hollow shape.
 *
 * @param element The element to build a target for.
 * @returns The outline path and band width, or `undefined` when the element is
 *   not hollow (in which case its box should hit-test normally).
 */
export declare function buildHollowHitOutline(element: PptxElement): HollowHitOutline | undefined;
/**
 * Whether a shape's container must let clicks through its box and hit-test only
 * its geometry: a frame (outline only) or a silhouette shape (a shape whose
 * shadow and glow are an SVG filter, so it carries no clip-path any more and its
 * box corners would otherwise capture clicks outside the geometry).
 */
export declare function passesClicksThroughBox(element: PptxElement): boolean;
//# sourceMappingURL=hollow-shape-hit-test.d.ts.map