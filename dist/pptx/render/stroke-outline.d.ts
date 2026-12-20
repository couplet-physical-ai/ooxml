/**
 * Stroked SVG OUTLINES: gradient/pattern lines (`a:ln/a:gradFill`,
 * `a:ln/a:pattFill`), stroke-only ("open") preset geometry, and centred
 * (`a:ln/@algn="ctr"`) solid lines.
 *
 * Every binding paints a shape's outline as a CSS `border`, which can only take
 * a single flat colour, can only outline a BOX, and - because `box-sizing:
 * border-box` puts the whole border INSIDE the element's declared box - can only
 * express `a:ln/@algn="in"`. That breaks three ways:
 *
 *  - A gradient outline was rendered with the parser's averaged `strokeColor`
 *    (two-tone came out flat, fade-to-transparent came out opaque), and a
 *    patterned outline with the pattern's foreground alone, so the hatching
 *    disappeared entirely.
 *  - An open preset (`<a:prstGeom prst="line"/>`, the connector family, `arc`,
 *    …) has no region to fill and no box to outline, so a CSS border drew a
 *    RECTANGLE where PowerPoint draws a line or an arc. See
 *    `./stroke-only-preset`.
 *  - `@algn="ctr"` is PowerPoint's DEFAULT (an omitted `@algn` means `ctr`, not
 *    `in`): the line straddles the shape's path, half outside the box and half
 *    over the fill. A `border-box` CSS border cannot straddle anything - it can
 *    only sit flush with the box edge - so every bordered shape at the default
 *    alignment rendered `strokeWidth / 2` too small on each edge. An SVG
 *    `<path>` stroke is centred on the path by definition, so routing the
 *    default-aligned case through this same overlay is the fix; `@algn="in"`
 *    keeps the cheap `border-box` CSS border, which is already exactly right.
 *
 * CSS has no way to fix any of these in place - `border-image` ignores
 * `border-radius` and cannot follow a `clip-path`, and no CSS property centres a
 * border on the box edge - so the outline is instead stroked as a real SVG path
 * laid over the element, using the shape's own resolved geometry. This module
 * turns an element into everything a binding needs for that overlay; the
 * bindings supply only the ~10 lines of view layer.
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { CustomPathMarkers } from './custom-path-markers.js';
import type { StrokeClipJoin } from './stroke-clip-outset.js';
import type { SvgGradientDef, SvgPatternDef } from './svg-gradient-paint.js';
/** The paint server an outline is stroked with: a gradient or a pattern. */
export type StrokeOutlinePaint = SvgGradientDef | SvgPatternDef;
/**
 * One parallel stroke of a compound (`a:ln/@cmpd`) line: its width, and its
 * perpendicular offset from the centre line in element px. A single line is one
 * strand at offset `0`.
 */
export interface StrokeOutlineStrand {
    strokeWidth: number;
    /**
     * `strokeWidth` as the inline CSS `stroke-width` to paint on screen: never
     * under one device pixel inside a stage (see `device-pixel-stroke`). Write it
     * as a style property next to the numeric attribute.
     */
    cssStrokeWidth: string;
    offset: number;
    /**
     * An inline CSS `transform` that snaps this strand to the device grid the way
     * PowerPoint's export does (see `snappedStrokeTransform`), set only for the
     * axis-aligned outline of a plain rectangle or a horizontal / vertical line.
     * Write it as a style property next to {@link cssStrokeWidth}.
     */
    cssTransform?: string;
    /**
     * Path data for this strand when it is not the outline's own `d`: the
     * edge bleed (see {@link buildStrokeOutline}) traces the widened clip's edge.
     */
    d?: string;
}
/** Everything needed to stroke one shape's outline as an SVG overlay. */
export interface StrokeOutline {
    /** Arrow decorations for an open custom-geometry path. */
    markers?: CustomPathMarkers | undefined;
    /** Path data in the element's own pixel space (viewBox `0 0 width height`). */
    d: string;
    /**
     * Paint server to define in `<defs>`, or `undefined` when the outline is
     * stroked with a flat colour (an open preset with an ordinary solid line).
     */
    paint: StrokeOutlinePaint | undefined;
    /** Ready-to-use SVG `stroke` value: `url(#…)` for a paint server, else a colour. */
    stroke: string;
    strokeWidth: number;
    /** Parallel strands to emit; one entry unless the line is compound. */
    strands: readonly StrokeOutlineStrand[];
    /** SVG `stroke-dasharray`, or `undefined` for a solid line. */
    dashArray: string | undefined;
    lineCap: 'butt' | 'round' | 'square';
    lineJoin: 'round' | 'bevel' | 'miter';
}
/** Narrowing helper for bindings, whose templates cannot narrow a union inline. */
export declare function isPatternPaint(paint: StrokeOutlinePaint | undefined): paint is SvgPatternDef;
/**
 * Convert a CSS `clip-path` value into path data in element pixel space.
 *
 * `getResolvedShapeClipPath` already returns `path('…')` for every preset the
 * ECMA evaluator covers (including `ellipse`, which the bindings otherwise paint
 * with `border-radius`), so that is the common case. `polygon()` from the static
 * table is converted point by point; anything else - `inset()`, or no clip at
 * all - falls back to the element's rectangle.
 */
export declare function outlinePathData(clipPath: string | undefined, width: number, height: number): string | undefined;
/** Whether a preset's pointer is part of the authored outline and may extend outside its body box. */
export declare function isWedgeCalloutPresetShape(shapeType?: string): boolean;
export interface PresetShapeVectorGeometry {
    d: string;
    minX: number;
    minY: number;
    maxX: number;
    maxY: number;
    viewWidth: number;
    viewHeight: number;
}
/** Resolve a preset outline into SVG path data plus any authored out-of-box bounds. */
export declare function getPresetShapeVectorGeometry(shapeType: string | undefined, width: number, height: number, adjustments?: Record<string, number>): PresetShapeVectorGeometry | undefined;
/**
 * The width of a centred, solid outline that straddles a clipped shape's edge,
 * or `0` when the shape has none (inset, dashed, absent, or not a closed shape).
 * The geometry cascade widens the shape's clip by this much; a dashed line is
 * excluded because fill would show through its gaps in the widened band.
 */
export declare function straddlingStrokeWidth(element: PptxElement): number;
/**
 * How the outline overlay joins its segments: the shape's `a:ln` join (round
 * when it declares none) and the miter limit the overlay inherits from its
 * wrapper (`a:miter/@lim`, else SVG's default of 4). The geometry cascade
 * shapes the corners of a widened clip to match.
 */
export declare function outlineStrokeJoin(element: PptxElement): StrokeClipJoin;
/**
 * Resolve the SVG overlay that paints an element's outline, or `undefined` when
 * the binding's CSS border is correct and cheaper (a closed shape whose line is
 * explicitly inset, `a:ln/@algn="in"`).
 *
 * Three things need the overlay: a gradient/pattern line, which a CSS border
 * cannot express; a stroke-only preset, which has no box to put a border on;
 * and a centred (`ctr`, the default) solid line, which a `border-box` CSS
 * border cannot straddle. The last two are painted with a flat colour, so
 * `paint` is `undefined` there and `stroke` carries the colour instead.
 */
export declare function buildStrokeOutline(element: PptxElement): StrokeOutline | undefined;
/**
 * The `viewBox` a binding must give the outline overlay: the element's PAINTED
 * box, i.e. its authored extent (see shared `getContainerStyle` /
 * `paintedElementSize`), floored at zero.
 *
 * Matching the viewBox to the painted box rather than to some other extent
 * keeps the user-space mapping 1:1 under `preserveAspectRatio="none"`: the
 * overlay `<svg>` is displayed at exactly the wrapper's own CSS width/height
 * (100%/100%), so its `viewBox` must equal the same box the wrapper itself
 * uses or the outline would be non-uniformly scaled. This used to be the
 * INTERACTIVE-only padded box (see `elementHitTargetStyle`); painting the
 * outline at that padded size in read-only rendering stretched a hairline
 * rule's border across a much taller box than it was authored at (issue #285).
 *
 * Returns `undefined` for a box under 1px on either side. A zero side would
 * hide the `<svg>`, and the 1px minimum size the bindings give it would stretch
 * a sub-pixel one. The path is then drawn in the wrapper's own pixels.
 */
export declare function strokeOutlineViewBox(element: PptxElement): string | undefined;
/**
 * Whether a binding should suppress its CSS border for this element because the
 * stroke overlay is painting the outline instead. Keeping both would draw the
 * averaged solid (or the pattern's bare foreground) underneath a gradient line,
 * and would box a stroke-only preset inside the rectangle it does not have.
 */
export declare function suppressesCssBorder(element: PptxElement): boolean;
//# sourceMappingURL=stroke-outline.d.ts.map