/**
 * Element CSS-style builders shared by the React, Vue, and Angular bindings.
 *
 * Holds the framework-agnostic, binding-identical portions of each binding's
 * element-style layer: the absolute container style (position / size / flip +
 * rotation transform / opacity / z-index / hidden) and the displayable
 * image-source resolution. Returns a neutral CSS map keyed in camelCase (both
 * Vue `CSSProperties` and Angular `[ngStyle]` accept camelCase keys), which
 * each binding casts to its framework's style type.
 *
 * The fill/stroke/geometry and text-block builders are intentionally NOT shared
 * here: the Vue and Angular implementations diverge (Vue resolves fills via the
 * shared structured fill/effect/3D builders and applies body insets; Angular
 * uses inline gradient/pattern/duotone builders and a different geometry
 * cascade), so each binding keeps its own to avoid changing render output.
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { CssStyleMap } from './element-style-transform.js';
/** Map a number to a CSS pixel string. */
export declare function px(n: number): string;
/**
 * The box an element is PAINTED in: its authored extent, unmodified (floored
 * at zero to guard against a negative/NaN size reaching CSS).
 *
 * This used to pad the box out to {@link MIN_ELEMENT_SIZE} in either axis, so
 * that a degenerate shape - a horizontal rule authored as
 * `<a:prstGeom prst="line"/>` with `cy="1"` EMU is the canonical one, whose box
 * rounds to a fraction of a pixel - stayed hoverable, clickable and draggable.
 * That padding was applied unconditionally, including in read-only rendering,
 * where nothing is hoverable or draggable at all: a solid-filled rect (or any
 * shape whose fill paints as the wrapper's `background-color`) got PADDED
 * FILL, so a 1-2px authored rule rendered as a 12-15px solid bar (issue #285).
 *
 * The padding survives, but only as a separate, interaction-only affordance:
 * see {@link elementHitTargetStyle}, which a binding renders as an extra
 * transparent overlay ONLY while the element is interactive/editable, and
 * which never changes this function's return value or the visible paint.
 */
export declare function paintedElementSize(el: PptxElement): {
    width: number;
    height: number;
};
/**
 * A transparent hit-target overlay for an element whose authored extent is
 * smaller than {@link MIN_ELEMENT_SIZE} in either axis, centred over the
 * element's (possibly sub-pixel) painted box. `undefined` when the authored
 * box already meets the minimum in both axes, which is the overwhelmingly
 * common case.
 *
 * A binding renders this as an extra sibling INSIDE the element's own
 * wrapper, absolutely positioned (so it can extend past the wrapper's own,
 * now-authored-size, bounds) and ONLY while the element is interactive/
 * editable: a click or drag landing on this transparent overlay bubbles to
 * the same ancestor handlers the (tiny) wrapper itself would receive a click
 * on, exactly reproducing the old always-padded box's grabbability without
 * ever enlarging the painted fill/stroke a read-only render shows (issue
 * #285). Never render this outside an interactive/editable surface: a
 * read-only viewer has nothing for it to make grabbable.
 */
export declare function elementHitTargetStyle(el: PptxElement): CssStyleMap | undefined;
/**
 * Whether a binding should render {@link elementHitTargetStyle}'s overlay at
 * all, for ANY element type (shape/text, image, chart, table, media, ole,
 * model3d, smartArt, equation, zoom, contentPart, ink, group, connector).
 *
 * The single source of truth for the interaction gate every binding's
 * per-type renderer must apply: interactive/editable AND not on the live
 * presentation stage. Centralising this (rather than each binding repeating
 * `interactive && !presenting` at each of its ~11 call sites) is what keeps a
 * future gate change (or a binding's copy of it) from drifting per element
 * type (issue #285 follow-up).
 */
export declare function shouldRenderHitTarget(interactive: boolean, presenting: boolean): boolean;
/**
 * The CSS height for an element's absolute container box.
 *
 * Every element type except a table renders at its authored (painted)
 * height. PowerPoint always sizes a `graphicFrame` holding a table to the
 * actual sum of its row heights: `a:tr/@h` is a MINIMUM, not a fixed height,
 * and a row whose cell text needs more room than that grows the row (and so
 * the whole table) taller than it. The authored `a:ext/@cy` PowerPoint writes
 * back is a cache of that computed sum as of the last save, not a hard clip,
 * so treating it as a fixed CSS height clips off however many trailing rows
 * no longer fit once THIS renderer's fonts (or simply more text than the
 * deck's last save had) need more vertical room than that cached value.
 * `minHeight` keeps a table from visually collapsing when its rows sum to
 * less than the authored extent (rounding, or a stale extent the other way).
 */
export declare function elementContainerHeightStyle(el: PptxElement, paintedHeightPx: number): CssStyleMap;
/**
 * Absolute container style: position, size, rotation, flip, opacity, z-index.
 * Mirrors the essentials of the React `getContainerStyle`.
 */
export declare function getContainerStyle(el: PptxElement, zIndex: number): CssStyleMap;
/**
 * Resolve a displayable image source for picture/image/media poster frames.
 *
 * The SVG variant is preferred over the raster one, which is not merely a
 * quality choice: `<a:blip>` can carry an `asvg:svgBlip` extension whose
 * `r:embed` is the ONLY relationship on the blip, so there is no raster
 * fallback at all. A resolver that looks solely at `imageData` renders those
 * pictures as an empty box, and real decks use exactly that shape for icon
 * artwork. PowerPoint paints the SVG when both are present, so preferring it
 * is also the higher-fidelity answer when a raster fallback does exist.
 */
export declare function getImageSrc(el: PptxElement, mediaDataUrls: Map<string, string>): string | undefined;
/**
 * `overflow` for a picture's container box.
 *
 * Pictures clip, because {@link getImageFitStyle} renders a crop by
 * deliberately painting the cropped-away part outside the frame. The one
 * exception is a blur with `@grow`, whose halo is MEANT to bleed past the
 * element box (see `getComputedEffectStyle().overflowVisible`); clipping there
 * would trade one visible defect for another. Mirrors React's container rule.
 */
export declare function getImageOverflow(el: PptxElement): 'hidden' | 'visible';
/**
 * How a picture's `<img>` should fill its frame, including the `<a:srcRect>`
 * source crop.
 *
 * CSS `object-fit` cannot express an OOXML source crop: `contain` and `cover`
 * pick a region of the FRAME, whereas `srcRect` picks a region of the SOURCE
 * bitmap which PowerPoint then stretches to fill the frame. The crop is
 * therefore rendered by scaling the image by the reciprocal of the surviving
 * region and translating the cropped-away part out of the (overflow-hidden)
 * frame. Skipping it does not merely mis-scale the picture, it shows the wrong
 * part of it: a deck that crops one wide composite image into several different
 * insets otherwise renders the same photo in every one of them.
 *
 * Callers must give the containing element `overflow: hidden`, since the
 * cropped branch deliberately paints outside the frame.
 *
 * Absent a crop, `<a:stretch><a:fillRect/></a:stretch>` (the default fill
 * mode) maps the ENTIRE source bitmap onto the destination rect, distorting
 * its aspect ratio if the frame's doesn't match. That is CSS `fill`, not
 * `cover`: `cover` crops to preserve aspect, which PowerPoint's own picture
 * placeholder never does on a plain (non-cropped) blip fill.
 *
 * @returns A neutral CSS map to spread onto the `<img>`; never `undefined`, so
 *          the uncropped case still pins the shared `fill` fit that every
 *          binding must agree on.
 */
export declare function getImageFitStyle(el: PptxElement): CssStyleMap;
/** The eight `a:srcRect` / `a:fillRect` inset fractions that place a picture. */
export interface ImageFitInsets {
    cropLeft: number;
    cropTop: number;
    cropRight: number;
    cropBottom: number;
    fillRectLeft: number;
    fillRectTop: number;
    fillRectRight: number;
    fillRectBottom: number;
}
/**
 * The `<img>` `transform` for ARBITRARY inset fractions, always padded to the
 * full `translate/scale translate/scale` list.
 *
 * The Morph engine interpolates a pair's insets SAMPLE BY SAMPLE (the crop and
 * the frame must compensate each other or the image visibly zooms, see
 * `morph-image-crop`), so it needs the mapping for values between two
 * elements', not just for whole elements.
 */
export declare function fitTransformsFromInsets(insets: ImageFitInsets): {
    placement: string;
    crop: string;
};
/**
 * The `<img>` `transform` that renders a picture's fill-rect placement and
 * source crop, as one string.
 *
 * This is the value {@link getImageFitStyle} puts on the element; it is exposed
 * separately so the Morph engine can animate BETWEEN two pictures' crops
 * without re-deriving the maths (issue #148: PowerPoint's "Scale Height" /
 * "Scale Width" is an `a:srcRect` crop, so a slide pair that differs only in
 * scale has identical frames and morphed as a hard cut).
 *
 * @param el - The picture element.
 * @param padToIdentity - When true, ALWAYS emits both the placement and the
 *   crop `translate`/`scale` pair, substituting an identity pair where the
 *   element has none. Two pictures then produce the same transform function
 *   list, which is what lets CSS interpolate them function-by-function instead
 *   of decomposing to a matrix (and lets an uncropped end of a pair sit at a
 *   true identity, so the element lands exactly on its static style).
 * @returns The transform value; `''` only when there is nothing to apply and
 *   `padToIdentity` is false.
 */
export declare function buildImageFitTransform(el: PptxElement, padToIdentity?: boolean): string;
/**
 * `el` re-expressed in its own container's frame: at the origin, unrotated,
 * unflipped and fully opaque. For rendering an element's content INSIDE a
 * wrapper that already carries its {@link getContainerStyle} (position,
 * rotation, flips, opacity), such as the 2D fallback slotted into a
 * `<pptx-three-view>` or an invisible hit-test copy, so none of those apply
 * twice. Memoised per element object, so a re-render keeps the same identity.
 */
export declare function elementInLocalFrame(el: PptxElement): PptxElement;
//# sourceMappingURL=element-style.d.ts.map