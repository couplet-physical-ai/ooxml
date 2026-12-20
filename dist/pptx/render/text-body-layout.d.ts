/**
 * `text-body-layout`: the `a:bodyPr` LAYOUT decisions, for all five bindings.
 *
 * `buildTextBlockStyle` owns the text body's typography (colour, font, line
 * height, insets). This module owns the box it is laid out in: how many columns
 * it has (`@numCol` / `@spcCol`), how tab characters advance (`a:tabLst` /
 * `@defTabSz`), where the text sits vertically (`@anchor`) and horizontally
 * (`@anchorCtr`), the CJK break rules (`@eaLnBrk` / `@latinLnBrk` /
 * `@hangingPunct`), and whether an overflowing body clips (`@vertOverflow` /
 * `@horzOverflow`).
 *
 * Why it exists: every one of those reached React ONLY. React composed them in
 * its private `getTextLayoutStyle`, while Vue / Angular / Svelte / Vanilla went
 * through `buildTextBlockStyle`, which had no branch for any of them. A
 * two-column body rendered as one column in four of five bindings, tabbed text
 * fell back to the browser's 8-character default in four, and `anchorCtr` and
 * `vertOverflow` were honoured by nobody at all - Vanilla even shipped a
 * "Column Spacing" inspector control whose value its renderer never read.
 *
 * The function returns a neutral CSS record; `buildTextBlockStyle` folds it in
 * for the four bindings that ask for `bodyLayout`, and React's
 * `getTextLayoutStyle` is a thin wrapper over it. One implementation, five
 * bindings.
 *
 * @module render/text-body-layout
 */
import type { PptxElement, TextStyle } from 'ooxml-core/pptx';
/** A neutral CSS record: camelCase property names, plain CSS values. */
export type TextBodyLayoutStyle = Record<string, string | number>;
/**
 * Resolved column layout for a text body.
 *
 * `count` is 1 for the overwhelmingly common single-column body, in which case
 * `gap` is `undefined` and a caller emits no multi-column CSS at all.
 */
export interface TextBodyColumns {
    /** `a:bodyPr/@numCol`, clamped to the schema's 1..16 range. */
    count: number;
    /**
     * `a:bodyPr/@spcCol` as a CSS length, or `undefined` for a single column.
     *
     * The schema default is 0 (`ST_PositiveCoordinate32`, "Specifies the space
     * between text columns... Default 0"), and 0 is what we emit for an omitted
     * attribute. React used to invent a `0.75em` gap here, which is neither the
     * authored value nor the spec default.
     */
    gap?: string;
}
/**
 * Resolve `a:bodyPr/@numCol` + `@spcCol` into a column count and CSS gap.
 *
 * @param textStyle The element's resolved text style, or `undefined`.
 * @returns The column decision; `count` is 1 when the body is single-column.
 */
export declare function resolveTextBodyColumns(textStyle: TextStyle | undefined): TextBodyColumns;
/**
 * Compute a CSS `tab-size` from parsed tab stops.
 *
 * CSS can only express ONE uniform advance, so a body with several stops is
 * approximated by the average distance between consecutive stops (a single stop
 * is used verbatim). When no stop is authored, `a:pPr/@defTabSz` (already in px)
 * supplies the interval, which is the value PowerPoint actually advances by; the
 * browser default of 8 characters is never right for a deck.
 *
 * Per-stop ALIGNMENT (`@algn="ctr"|"r"|"dec"`) and leader glyphs cannot be
 * expressed as `tab-size`; those need a measured inline layout, which
 * `text-tab-layout` / `text-tab-run-build` provide via `ParagraphRun.tabLines`
 * for a run whose text actually contains a tab.
 *
 * @param tabStops    Parsed `a:tabLst` entries (positions in px).
 * @param defaultTabSize `a:pPr/@defTabSz` in px.
 * @returns A CSS `tab-size` value, or `undefined` when nothing is authored.
 */
export declare function computeTabSize(tabStops: TextStyle['tabStops'], defaultTabSize?: number): string | undefined;
/**
 * `a:bodyPr/@vertOverflow` / `@horzOverflow` as a CSS overflow decision.
 *
 * The spec's `clip` and `ellipsis` both mean "do not let the text escape the
 * shape"; `overflow` (and an omitted attribute) mean it may spill, which is what
 * PowerPoint does by default and what every binding already did.
 *
 * Both axes are clipped together even when only one is authored, because CSS
 * forbids the mixed state: setting one axis to `hidden` while the other stays
 * `visible` computes the visible one to `auto`, which paints a scrollbar inside
 * the shape. Clipping the other axis as well is the lesser deviation, and only
 * reachable on a body that authored a clip in the first place.
 *
 * @returns `'hidden'` when the body must clip, otherwise `undefined`.
 */
export declare function resolveTextOverflowClip(textStyle: TextStyle | undefined): 'hidden' | undefined;
/**
 * Build the CSS for one element's text-body BOX (as opposed to its typography).
 *
 * Emits, in this order so a later rule can override an earlier one:
 *
 *  1. the column box (`display: block` + `column-count` + `column-gap` +
 *     `column-fill: auto` + `align-content` for `@anchor` + `direction` for
 *     `@rtlCol`) when `@numCol > 1`, otherwise the flex column with the
 *     `@anchor` justification;
 *  2. `align-items: center` for `@anchorCtr="1"`;
 *  3. `tab-size`;
 *  4. the kinsoku rules, last, because `@latinLnBrk` legitimately overrides the
 *     default `word-break`.
 *
 * `@vertOverflow` is deliberately NOT here: it has to beat the `wrap="none"` and
 * linked-text-box overflow rules `buildTextBlockStyle` applies afterwards, so it
 * is folded in there (see {@link resolveTextOverflowClip}).
 *
 * @param element The element whose text body is being laid out.
 * @returns A neutral CSS record, empty for an element with no text properties.
 *          Every length is already a unit-suffixed string, so no `pxLengths`
 *          conversion applies to it.
 */
export declare function buildTextBodyLayoutStyle(element: PptxElement): TextBodyLayoutStyle;
/**
 * `a:bodyPr/@rot` (and `@upright`) as a CSS `transform` value.
 *
 * `@rot` rotates the text body inside an otherwise unrotated shape
 * (PowerPoint's "Text Options > Text Box > custom angle"). Core stores it in
 * degrees, clockwise positive, which is also CSS's sense, so the mapping is
 * direct.
 *
 * `@upright` keeps the text screen-upright when the SHAPE itself carries its
 * own rotation (`element.rotation`, from `xfrm/@rot`): PowerPoint counter-
 * rotates the text body by exactly the shape's own angle so the glyphs stay
 * level while the shape's outline still turns. Both angles land on the same
 * transform (the text body nested inside the already-rotated shape), so they
 * compose into one `rotate()` rather than two separate declarations.
 *
 * Returns `undefined` when neither angle is authored, so a caller can compose
 * this with its own transforms without emitting a no-op `rotate(0deg)`.
 *
 * @param element The element whose text body may be rotated and/or upright.
 * @returns e.g. `'rotate(45deg)'`, or `undefined`.
 */
export declare function getTextBodyRotationTransform(element: PptxElement): string | undefined;
/**
 * `a:bodyPr/@vertOverflow="ellipsis"` as a CSS multi-line clamp.
 *
 * `resolveTextOverflowClip` treats `ellipsis` the same as `clip` (both just
 * hide the overflow), which is honest about a plain single-line
 * `text-overflow: ellipsis` not applying to the multi-line, wrapped text a
 * PowerPoint text body actually renders. `-webkit-line-clamp` (now supported
 * by every major engine, including Firefox, despite the prefix) is the one
 * CSS mechanism that truncates WRAPPED text with a trailing "…" glyph, but it
 * needs a line COUNT, not a pixel height, so this estimates one from the
 * body's own content box and resolved line height.
 *
 * @param textStyle      The element's resolved text style.
 * @param contentHeightPx The text body's content-box height in px (the
 *                        element's own height minus its insets). A
 *                        non-positive value (an unset or too-small box)
 *                        clamps to one line rather than emitting no clamp.
 * @param lineHeightPx    The resolved single-line height in px.
 * @returns The clamp CSS, or `{}` when `@vertOverflow` is not `ellipsis` or
 *          `lineHeightPx` is unusable (so the caller's plain clip still wins).
 */
export declare function resolveVertOverflowEllipsisStyle(textStyle: TextStyle | undefined, contentHeightPx: number, lineHeightPx: number): TextBodyLayoutStyle;
//# sourceMappingURL=text-body-layout.d.ts.map