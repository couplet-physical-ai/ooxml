import { drawingSchemeColors, type SmartArtObject, type ThemePalette } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
/** Compatibility alias for the shared workbook DrawingML theme mapping. */
export declare const smartArtSchemeColors: typeof drawingSchemeColors;
/**
 * Paints a SmartArt frame into `node`. The shared SVG scales to the positioned frame,
 * following both zoom and drawing resize without clipping the original cached extent.
 */
export declare function paintSmartArt(ctx: EditorContext, node: HTMLElement, obj: SmartArtObject, theme: ThemePalette | undefined, size?: {
    w: number;
    h: number;
}, pictureResolver?: (partName: string) => string | undefined): void;
