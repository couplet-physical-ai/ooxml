/**
 * The SmartArt Design galleries (Change Colors, SmartArt Styles) as `office-ui-gallery` state, for
 * any product: Office's full built-in catalogue from `ooxml-core/diagram`
 * (`DIAGRAM_NATIVE_COLOR_ENTRIES`, `DIAGRAM_NATIVE_STYLE_ENTRIES`), the tiles from
 * `./definition-tiles`. Item ids are the definitions' short ids (`accent1_2`, `3d1`); a product
 * applies a pick with `builtinSmartArtFormatChange` of `ooxml-core/diagram/builtin`. A product
 * passes its theme colours, the diagram's applied colour or style id (a `uniqueId`, or an id
 * this package wrote for a model scheme), and a translator that receives the English name.
 */
import { type DiagramColorEntry } from 'ooxml-core/diagram/ui';
import type { OfficeGalleryState } from '../ribbon/gallery.js';
import { type SmartArtThemeColors } from './definition-tiles.js';
/** Resolved theme accents, `accent1` to `accent6`, as CSS colours. */
export type SmartArtAccents = Partial<Record<DiagramColorEntry['accents'][number], string>>;
/** Receives an English name and returns it translated. */
export type SmartArtGalleryTranslate = (english: string) => string;
/** Change Colors: Office's sections (Primary Theme Colors, Colorful, Accent 1 to 6). */
export declare function smartArtColorsGalleryState(theme: SmartArtAccents | SmartArtThemeColors, current: string | undefined, t?: SmartArtGalleryTranslate): OfficeGalleryState;
/** SmartArt Styles: Best Match for Document and 3-D, drawn in Accent 1. */
export declare function smartArtStylesGalleryState(accent1: string | undefined, current: string | undefined, t?: SmartArtGalleryTranslate): OfficeGalleryState;
