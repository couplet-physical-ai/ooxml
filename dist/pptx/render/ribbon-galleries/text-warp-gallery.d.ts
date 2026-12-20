/**
 * The inspector's Text Warp (WordArt Transform) picker: every OOXML `a:prstTxWarp` preset of
 * `TEXT_WARP_PRESETS`, one tile each drawn from `warpPreviewPath`. A pick sets the text style's
 * `textWarpPreset`; No Transform clears it.
 *
 * @module render/ribbon-galleries/text-warp-gallery
 */
import type { PptxTextWarpPreset, TextStyle } from 'ooxml-core/pptx';
import type { RibbonGalleryModule } from './gallery-module.js';
import type { RibbonGalleryDescriptor } from './gallery-types.js';
/** The Text Warp gallery for text warped by `current` (none is No Transform). */
export declare function buildTextWarpGallery(current: PptxTextWarpPreset | undefined, disabled?: boolean): RibbonGalleryDescriptor;
/**
 * The text style change a Text Warp tile makes: its preset, or none for No Transform. Undefined
 * for an id that is not a preset.
 */
export declare function textWarpStyle(itemId: string): Pick<TextStyle, 'textWarpPreset'> | undefined;
export declare const TEXT_WARP_GALLERY: RibbonGalleryModule;
//# sourceMappingURL=text-warp-gallery.d.ts.map