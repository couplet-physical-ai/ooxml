/**
 * inspector-helpers.ts: Pure (no framework) helpers for the inspector panel.
 *
 * Readers extract display values from a PptxElement (with sensible defaults),
 * and patch builders produce shallow-merge-ready Partial<PptxElement> objects
 * for the binding's element-update path. Shared across React, Vue, and Angular.
 */
import type { PlaceholderDefaults, PptxElement, PptxThemeColorRef, ShapeStyle, TextStyle } from 'ooxml-core/pptx';
/**
 * PowerPoint's own presentation-level default text style (`p:defaultTextStyle
 * /a:lvl1pPr/a:defRPr@sz`) is 1800 (18pt), so a shape with no explicit font
 * size renders at 18pt in real PowerPoint, not 12pt. Kept as the last-resort
 * fallback below the deck's actual default when {@link fontSizeOf} is given one.
 */
export declare const DEFAULT_FONT_SIZE = 18;
/**
 * Returns the fill colour of the element's shapeStyle, or a white default.
 * Only meaningful for elements that pass `hasShapeProperties`.
 */
export declare function fillColorOf(el: PptxElement): string;
/**
 * Returns the stroke colour of the element's shapeStyle, or a black default.
 * Only meaningful for elements that pass `hasShapeProperties`.
 */
export declare function strokeColorOf(el: PptxElement): string;
/**
 * Returns the text colour from the element's textStyle, or a black default.
 * Only meaningful for elements that pass `hasTextProperties`.
 */
export declare function textColorOf(el: PptxElement): string;
/**
 * Returns the font size (in points) from the element's textStyle.
 *
 * Falls back, in order, to: the deck's presentation-level default text style
 * (`p:defaultTextStyle`, passed as `presentationDefault` when the caller has
 * one), then `DEFAULT_FONT_SIZE` (18pt, matching PowerPoint's own
 * `a:lvl1pPr/a:defRPr@sz="1800"` when neither is available).
 */
export declare function fontSizeOf(el: PptxElement, presentationDefault?: PlaceholderDefaults): number;
/**
 * Returns whether the element's text is bold: every content run effectively
 * bold (run style, else the body style), false when absent. Derived from the
 * runs, not the body alone, so a box whose runs are all bold at run level
 * reads as bold and a mixed box does not (see `selection-format-state`).
 */
export declare function isBold(el: PptxElement): boolean;
/** Returns whether the element's text is italic (see {@link isBold} for the run rule). */
export declare function isItalic(el: PptxElement): boolean;
/** Returns whether the element's text has underline (see {@link isBold} for the run rule). */
export declare function isUnderline(el: PptxElement): boolean;
/**
 * Changes to apply to shapeStyle: a subset of ShapeStyle fields editable
 * from the inspector panel.
 */
export interface ShapeStyleChanges {
    fillColor?: string;
    /**
     * Set alongside `fillColor` when the colour came from a theme swatch (wins
     * on save); pass `undefined` explicitly when clearing a previously-stored
     * ref (a custom hex or recent-colour pick has no theme identity).
     */
    fillColorRef?: PptxThemeColorRef;
    strokeColor?: string;
    /** Same contract as {@link fillColorRef}, for the stroke colour. */
    strokeColorRef?: PptxThemeColorRef;
}
/**
 * Builds a Partial<PptxElement> patch that merges the given changes into the
 * element's existing shapeStyle without dropping any other shapeStyle fields.
 */
export declare function shapeStylePatch(el: PptxElement, changes: ShapeStyleChanges): Partial<PptxElement>;
/**
 * The style change a line colour pick makes on `el`: `shapeOutlineChange`
 * against the element's own style, so a pick on a shape whose line does not
 * show also turns the line on. Pass `ref` for a theme-swatch pick; omit it to
 * clear a previously-stored ref.
 */
export declare function strokeColorChange(el: PptxElement, hex: string, ref?: PptxThemeColorRef): Partial<ShapeStyle>;
/** The patch a line colour pick makes on `el`: {@link strokeColorChange} in its `shapeStyle`. */
export declare function strokeColorPatch(el: PptxElement, hex: string, ref?: PptxThemeColorRef): Partial<PptxElement>;
/**
 * Changes to apply to textStyle: a subset of TextStyle fields editable
 * from the inspector panel.
 */
export interface TextStyleChanges {
    color?: string;
    /** Same contract as {@link ShapeStyleChanges.fillColorRef}, for the text colour. */
    colorRef?: PptxThemeColorRef;
    fontSize?: number;
    bold?: boolean;
    italic?: boolean;
    underline?: boolean;
}
/**
 * Builds a Partial<PptxElement> patch that merges the given changes into the
 * element's existing textStyle without dropping any other textStyle fields.
 */
export declare function textStylePatch(el: PptxElement, changes: Partial<TextStyle>): Partial<PptxElement>;
/**
 * A whole-text style edit (no characters selected): body and paragraph
 * properties go where {@link textStylePatch} puts them, and the run properties
 * (colour, bold, size, ...) also to every run, since a run is painted from its
 * own style. A run never receives a body property.
 */
export declare function wholeTextStylePatch(el: PptxElement, updates: Partial<TextStyle>): Partial<PptxElement>;
/** Apply an ordinary-text model pixel size to the element and all of its runs. */
export declare function textFontSizePatch(el: PptxElement, fontSize: number): Partial<PptxElement>;
/**
 * Apply a font family to the element and all of its runs, the way
 * {@link textFontSizePatch} applies a size. Setting it on the body alone left
 * every run that names its own `a:latin` in the old face, so a whole-box pick
 * from the ribbon changed nothing; the runs also carry the same-face `a:ea` /
 * `a:cs` slots along (see `font-family-update.ts`).
 */
export declare function textFontFamilyPatch(el: PptxElement, fontFamily: string): Partial<PptxElement>;
//# sourceMappingURL=inspector-helpers.d.ts.map