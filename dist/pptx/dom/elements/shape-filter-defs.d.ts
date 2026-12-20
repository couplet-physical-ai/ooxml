import type { PptxElement } from 'ooxml-core/pptx';
/**
 * Hidden SVG definitions referenced by shape-level effect filters: the DAG
 * duotone recolour (`filter: url(#dag-duotone-<id>)`), the soft-edge feather
 * (`filter: url(#soft-edge-<id>)`, emitted by shared `getEffectFilterCss`), and
 * the `a:sp3d` bevel lighting model (`filter: url(#bevel-light-<id>)`, emitted
 * by shared `getComputed3dStyle`). All three `filter` CSS references already
 * ride on the shape `<div>`; this injects the matching `<filter>` markup so
 * those references resolve.
 */
export declare function renderShapeFilterDefs(doc: Document, element: PptxElement): SVGSVGElement | null;
/**
 * DAG fill-overlay tint layer: an absolutely-positioned, blended `<div>` painted
 * over the element (rather than blending the whole element, which would also
 * tint text/children). Returns `null` when no overlay colour was parsed. Mirrors
 * Vue's `ShapeEffectOverlay` fill-overlay layer.
 */
export declare function renderShapeFillOverlay(doc: Document, element: PptxElement): HTMLElement | null;
/**
 * `a:reflection` mirrored-sibling node: a cross-browser replacement for
 * `-webkit-box-reflect` (Firefox never implemented that property, so
 * reflections rendered nothing there at all). Positioned/transformed/masked
 * by shared's `getReflectionWrapperStyle`; painted inside with a full inert
 * clone of the element's own rendered content - fill, outline, its text
 * body, and for a group its children - not just its resolved fill (see
 * `buildReflectionMirrorContent`). Works for a group too: a group has no
 * `shapeStyle` of its own, but `getComputedEffectStyle` resolves
 * `p:grpSpPr/a:effectLst/a:reflection` from `groupEffectStyle` for one.
 */
export declare function renderReflectionOverlay(doc: Document, element: PptxElement, mediaDataUrls: ReadonlyMap<string, string>): HTMLElement | null;
/**
 * Stroked SVG OUTLINE painted over the element, following the shape's own
 * geometry, for the two cases a CSS `border` cannot paint:
 *
 *  - a gradient / pattern line (`a:ln/a:gradFill`, `a:ln/a:pattFill`): a border
 *    takes a single flat colour, so a gradient outline was drawn with the
 *    parser's averaged `strokeColor` and a patterned one lost its hatching;
 *  - a stroke-only ("open") preset (`line`, `arc`, the connector family): it has
 *    no region to fill and no box to outline, so a border drew a RECTANGLE.
 *
 * `element-styles.ts` drops the CSS border for these shapes so neither the flat
 * colour nor the box shows underneath this overlay.
 */
/**
 * Transparent outline hit band for an unfilled, textless shape. Its container is
 * `pointer-events: none` so clicks fall through to whatever it is drawn over;
 * this opts the OUTLINE back in (same trick as the connector hit target).
 */
export declare function renderHollowHitOutline(doc: Document, element: PptxElement): SVGSVGElement | null;
/**
 * The clipped child layer that paints a gradient, pattern or picture fill of a
 * silhouette shape (see `silhouette-fill-layer`), or `null`.
 */
export declare function renderShapeFillLayer(doc: Document, element: PptxElement): HTMLElement | null;
/**
 * Per-sub-path FILL overlay, for a multi-sub-path preset (`smileyFace`'s open
 * eyes, `actionButtonBlank`'s darkened bevel well) or custom geometry whose
 * sub-paths carry their own `@fill` mode, which cannot share one CSS
 * `background-color`. `element-styles.ts` drops the container fill for these
 * (via shared `suppressesCssFill`) so this layered SVG paints it instead, each
 * sub-path with its own resolved fill. Returns `null` for the ordinary case
 * (a single merged fill is correct).
 */
export declare function renderShapeSubpathFillOverlay(doc: Document, element: PptxElement): SVGSVGElement | null;
export declare function renderStrokeOutline(doc: Document, element: PptxElement): SVGSVGElement | null;
//# sourceMappingURL=shape-filter-defs.d.ts.map