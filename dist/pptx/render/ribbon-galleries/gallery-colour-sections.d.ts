/**
 * The colour picker the ribbon's colour galleries share (Table Design > Shading and Pen Color):
 * the deck's Theme Colors (each base colour over its five lighter and darker steps), Office's
 * Standard Colors, the viewer's Recent Colors, and the More Colors and Eyedropper commands under
 * them. A gallery builds its sections and footer here and resolves a pick with
 * {@link resolveColourGalleryPick}, so the two galleries cannot drift apart.
 *
 * @module render/ribbon-galleries/gallery-colour-sections
 */
import type { PptxThemeColorRef } from 'ooxml-core/pptx';
import type { RibbonGalleryAction, RibbonGalleryContext, RibbonGallerySection } from './gallery-types.js';
/** Footer ids of the commands that ask for a colour (the pick's `action` carries it). */
export declare const MORE_COLORS_ID = "moreColors";
export declare const EYEDROPPER_ID = "eyedropper";
/** What the selection carries now, for the applied mark. */
export interface ColourGalleryCurrent {
    hex?: string | undefined;
    ref?: PptxThemeColorRef | undefined;
}
/** A resolved pick: the colour and, for a Theme Colors swatch, its scheme reference. */
export interface ColourGalleryPick {
    hex: string;
    ref?: PptxThemeColorRef;
}
/** Theme Colors, Standard Colors and, when the viewer has any, Recent Colors. */
export declare function colourGallerySections(ctx: RibbonGalleryContext, current: ColourGalleryCurrent | undefined): RibbonGallerySection[];
/** Recent colours, with an applied mark unless another swatch is already marked. */
export declare function recentColourSection(ctx: RibbonGalleryContext, active: string | undefined): RibbonGallerySection | undefined;
/** More Colors (the browser's colour dialog, starting at `value`) and Eyedropper. */
export declare function colourGalleryFooter(moreLabelKey: string, moreLabel: string, value: string | undefined): RibbonGalleryAction[];
/**
 * The colour tile or command `itemId` stands for. More Colors and Eyedropper bring theirs as
 * `action`, and the colour joins the viewer's Recent Colors (`ctx.rememberColor`), as in
 * PowerPoint. Undefined for an id that is not a colour of this picker.
 */
export declare function resolveColourGalleryPick(itemId: string, ctx: RibbonGalleryContext, action?: string): ColourGalleryPick | undefined;
//# sourceMappingURL=gallery-colour-sections.d.ts.map