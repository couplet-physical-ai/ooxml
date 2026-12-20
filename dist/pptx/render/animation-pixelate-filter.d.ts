/**
 * `animation-pixelate-filter` - the `p:animEffect/@filter="pixelate"` mosaic
 * reveal/conceal: a genuinely blocky, content-preserving grid dissolve built
 * from a small, FIXED set of SVG `<filter>`s. The generated `@keyframes` CSS
 * references them as `filter: url(#pptx-pixelate-<n>)`, and
 * {@link ensurePixelateFilterDefs} adds the one hidden `<svg>` that holds them
 * (`getEffectKeyframes` calls it), so a binding has nothing to wire up. They
 * used to be self-contained `data:image/svg+xml` references, which Chromium
 * resolves but WebKit does not.
 *
 * How the mosaic works (SVG filter primitives only, no canvas/WebGL):
 *  1. `feFlood` paints a small opaque square (the "dot") sized `x=0 y=0
 *     width=<dot> height=<dot>` inside a coordinate space that uses
 *     `primitiveUnits="objectBoundingBox"`, so `<dot>` is a FRACTION of the
 *     element's own box, not an absolute pixel size.
 *  2. `<feComposite in="dot" width="<tile>" height="<tile>"/>` (no `in2`)
 *     re-declares that dot's filter SUBREGION as the larger `<tile>` pitch,
 *     so the dot now sits inside extra transparent margin: this margin is
 *     what becomes the "grout" gap between cells once tiled.
 *  3. `<feTile>` repeats that dot-plus-margin tile across the whole element,
 *     producing an evenly spaced grid of opaque squares.
 *  4. A final `<feComposite in="SourceGraphic" in2="grid" operator="in"/>`
 *     masks `SourceGraphic` through that grid: each visible square shows the
 *     element's OWN real painted content at that screen position (not a
 *     repeated/duplicated sample from elsewhere), and the grout gaps are
 *     fully transparent. This is the standard "SVG pixelate filter" recipe.
 *
 * Because `primitiveUnits="objectBoundingBox"` scales the whole filter with
 * the element's own size, a small FIXED number of filter defs (one per
 * mosaic "coarseness" level, {@link PIXELATE_LEVELS}) covers every element
 * regardless of its pixel dimensions, matching this engine's "one static
 * `@keyframes` block per effect" shape (see `animation-keyframes.ts`'s
 * module doc): nothing here is keyed by element id, unlike
 * `visual-effects.ts`'s per-element soft-edge/duotone `<filter>`s, which DO
 * need a binding to inject matching DOM `<defs>`.
 *
 * CSS cannot interpolate `filter: url(...)` between two distinct filters, so
 * playback is a fixed sequence of DISCRETE steps: coarse -> fine for a
 * reveal (`pixelateIn`), fine -> coarse for a conceal (`pixelateOut`), each
 * one its own keyframe percentage. The browser's default
 * non-interpolatable-property behaviour (hold the earlier value, then flip
 * at the midpoint to the next keyframe's value) turns that into the
 * coarsening/refining animation, while `opacity` keeps ramping smoothly
 * across the same stops.
 *
 * A non-square element gets non-square mosaic cells (objectBoundingBox
 * fractions apply independently to the box's width and height), which is an
 * accepted approximation, the same tradeoff `animation-mask-reveal.ts` makes
 * for `diamondOut`/`wedgeOut`.
 *
 * ## Verified against real PowerPoint: there is no PowerPoint animation here
 *
 * Checked against PowerPoint 2016 (Office16 x64) via COM automation:
 * `Presentation.CreateVideo` on `e2e/fixtures/pixelate-filter.pptx` (a bare,
 * non-preset `p:animEffect filter="pixelate" transition="in"` click step),
 * frame-diffed against an otherwise byte-identical control deck where only
 * the `filter` value was swapped to `"dissolve"` (a real, Basic-gallery,
 * PowerPoint-rendered SMIL filter). The control deck visibly dissolves: an
 * early frame (mid-reveal, dithered) differs pixel-for-pixel from a later,
 * settled frame. The pixelate deck does not: the earliest and latest frames
 * of its click step are byte-for-byte identical, and the target shape is
 * already fully painted at full opacity from the very first rendered frame.
 * PowerPoint 2016 performs NO animation at all for `filter="pixelate"`, not
 * a mosaic, not a fade, not even a hide-then-reveal: it silently snaps
 * straight to the resolved end state, the same way it treats a build effect
 * it cannot interpret.
 *
 * So there is no PowerPoint frame sequence for this module's mosaic to be
 * verified AGAINST. `pixelate` is a schema-legal `ST_TransitionFilterType`
 * value (ECMA-376 20.1.8.49) with no host implementation in real PowerPoint,
 * not a rendered effect whose timing this engine could match. The block-size
 * progression ({@link PIXELATE_LEVELS}) and step count are therefore a
 * deliberate, hand-tuned design choice, not a fit to any PowerPoint
 * reference: they exist so a file authored by a non-PowerPoint tool with
 * this filter value gets a genuine, content-preserving reveal in this viewer
 * instead of the silent instant-snap PowerPoint itself falls back to.
 *
 * @module render/animation-pixelate-filter
 */
/**
 * Mosaic "coarseness" levels, coarsest first: each is the tile pitch as a
 * fraction of the element's own bounding box. Loosely mirrors a progression
 * of on-screen pixel sizes (imagine roughly 32px down to roughly 2px on a
 * typical slide-sized element) expressed as size-independent fractions
 * instead of absolute pixels.
 */
export declare const PIXELATE_LEVELS: readonly number[];
/** The id of the hidden `<svg>` that holds every level's `<filter>`. */
export declare const PIXELATE_FILTER_DEFS_ID = "pptx-pixelate-defs";
/** Every level's `<filter>`, as the markup of one hidden `<svg>`. */
export declare const PIXELATE_FILTER_DEFS_MARKUP: string;
/**
 * `filter: url(#id)` values, one per {@link PIXELATE_LEVELS} entry (coarsest
 * first, same order/index). They reference filters in the same document, which
 * {@link ensurePixelateFilterDefs} adds: WebKit resolves a CSS `filter: url()`
 * only within the document, so self-contained `data:image/svg+xml` references
 * painted no mosaic in Safari (#290).
 */
export declare const PIXELATE_FILTER_VALUES: readonly string[];
/**
 * Add the hidden `<svg>` holding the pixelate filters to `doc` once. Safe to
 * call repeatedly and where there is no document (server rendering).
 */
export declare function ensurePixelateFilterDefs(doc?: Document | undefined): void;
/**
 * `pixelateIn` keyframes: opacity 0 -> 1 while the mosaic refines from the
 * coarsest level down to fully resolved (`filter: none`).
 */
export declare const PIXELATE_IN_KEYFRAMES: string;
/**
 * `pixelateOut` keyframes: opacity 1 -> 0 while the mosaic coarsens from
 * fully resolved (`filter: none`) down to the coarsest level.
 */
export declare const PIXELATE_OUT_KEYFRAMES: string;
//# sourceMappingURL=animation-pixelate-filter.d.ts.map