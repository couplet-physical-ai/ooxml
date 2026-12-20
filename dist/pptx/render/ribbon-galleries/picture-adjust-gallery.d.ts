/**
 * The engine the Picture Format > Adjust galleries (Corrections, Color,
 * Artistic Effects) share: a gallery is a list of titled sections of
 * {@link AdjustPreset}s, each of which knows what it writes onto the
 * picture's `imageEffects`, whether the picture already carries it, and how
 * its tile previews. The three galleries differ only in their presets.
 *
 * A pick is a plain `imageEffects` patch (a14 Corrections / Color fields and
 * the recolor fields core already parses, renders and serialises), so it
 * round-trips on save with no new serialisation.
 *
 * @module render/ribbon-galleries/picture-adjust-gallery
 */
import type { PptxElement, PptxImageEffects } from 'ooxml-core/pptx';
import type { RibbonGalleryModule } from './gallery-module.js';
import type { RibbonGalleryContext, RibbonGalleryId } from './gallery-types.js';
import type { PictureAdjustPreview } from './picture-adjust-tile-svg.js';
/** One tile: what it writes, whether it is current, how it previews. */
export interface AdjustPreset {
    id: string;
    labelKey: string;
    labelParams?: Readonly<Record<string, string | number>>;
    /** English fallback name. */
    label: string;
    /** The `imageEffects` keys a pick sets; `undefined` removes a key. */
    changes: (effects: PptxImageEffects) => Partial<PptxImageEffects>;
    /** True when `effects` already carries this preset. */
    applied: (effects: PptxImageEffects) => boolean;
    preview: PictureAdjustPreview;
}
export interface AdjustSection {
    id: string;
    titleKey?: string;
    title?: string;
    columns: number;
    presets: AdjustPreset[];
}
export declare function isPictureElement(element: PptxElement | null): element is PptxElement;
/** The picture's image effects (empty when it has none). */
export declare function pictureEffects(element: PptxElement): PptxImageEffects;
/** `imageEffects` merged with `changes`, dropping keys set to `undefined`. */
export declare function mergeImageEffects(effects: PptxImageEffects, changes: Partial<PptxImageEffects>): PptxImageEffects;
/** Case-insensitive `#RRGGBB` equality. */
export declare function sameHex(a: string | undefined, b: string): boolean;
/** Build a gallery module from its title and its presets (which may depend on the theme). */
export declare function adjustGalleryModule(id: RibbonGalleryId, labelKey: string, label: string, sectionsFor: (ctx: RibbonGalleryContext) => AdjustSection[]): RibbonGalleryModule;
//# sourceMappingURL=picture-adjust-gallery.d.ts.map