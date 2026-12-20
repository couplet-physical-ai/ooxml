import { type PdfImageResource } from 'ooxml-core/pdf/write';
import type { PdfExportDiagnosticCode } from './pdf-export-diagnostics.js';
import type { ImageItem, Matrix, PdfClip, SvgItem } from './pdf-vector-display-list.js';
export declare const FILTER_REASON = "filterAsPicture";
export declare const BLEND_REASON = "blendAsPicture";
export declare const THREE_D_REASON = "threeDAsPicture";
export declare const MEDIA_REASON = "mediaAsPicture";
export declare const TEXT_SHADOW_REASON = "textShadowAsPicture";
export declare const SEARCHABLE_NOTE = "searchableText";
export declare const OPACITY_NOTE = "groupOpacity";
export declare const SVG_REASON = "svgAsPicture";
export declare const MEDIA_TAGS: Set<string>;
export interface Box {
    x: number;
    y: number;
    w: number;
    h: number;
}
export declare const px: (value: string) => number;
/** An image item whose picture is decoded or captured later. */
export declare function placeholderImage(matrix: Matrix, clips: readonly PdfClip[], alpha: number, box: Box): ImageItem;
/** The stage-px rectangle `box` covers once painted with `matrix`, padded and kept on the slide. */
export declare function paintedBounds(matrix: Matrix, box: Box, pad: number, width: number, height: number): Box | undefined;
/** How far past its box an effect's picture reaches (blur and shadow spread). */
export declare const effectPad: (reason: PdfExportDiagnosticCode, box: Box) => number;
/** Why the element and its subtree must be a picture (`undefined` when they can be vector). */
export declare function subtreeRasterReason(el: Element, style: CSSStyleDeclaration, clipReadable: boolean): PdfExportDiagnosticCode | undefined;
export declare const hasText: (el: Element) => boolean;
export declare const hasOwnText: (el: Element) => boolean;
/** The padding box (inside the borders), where `overflow` clips children. */
export declare function paddingBox(style: CSSStyleDeclaration, box: Box): Box;
/** The content box (inside borders and padding). */
export declare function contentBox(style: CSSStyleDeclaration, box: Box): Box;
/** A clip to `box` in the space `matrix` maps to the stage. */
export declare const boxClip: (matrix: Matrix, box: Box) => PdfClip;
/** Whether `el` is a cell of a `border-collapse: collapse` table. */
export declare function isCollapsedCell(el: Element, style: CSSStyleDeclaration, view: Window): boolean;
/**
 * An inline `<svg>` as a display item, or `undefined` when the shared converter cannot write
 * it (filters, masks, patterns, foreign objects, or anything it reports as a fallback).
 */
export declare function inlineSvgItem(el: SVGSVGElement, style: CSSStyleDeclaration, matrix: Matrix, clips: readonly PdfClip[], alpha: number, content: Box): {
    item: SvgItem;
    hrefs: string[];
    images: Map<string, PdfImageResource>;
} | undefined;
/** Fit a decoded picture into its box like `object-fit` / `background-size`. */
export declare function fitImage(item: ImageItem, image: PdfImageResource, fit: 'cover' | 'contain'): void;
//# sourceMappingURL=pdf-vector-collect-parts.d.ts.map