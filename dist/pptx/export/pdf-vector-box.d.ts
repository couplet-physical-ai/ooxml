import type { PdfExportDiagnosticCode } from './pdf-export-diagnostics.js';
import type { ImageItem, Matrix, PathItem, PdfClip } from './pdf-vector-display-list.js';
export interface BoxGeometry {
    x: number;
    y: number;
    width: number;
    height: number;
}
/** A background picture to decode later into `item` (already in paint order). */
export interface BoxImageRequest {
    href: string;
    fit: 'fill' | 'cover' | 'contain';
    item: ImageItem;
}
export interface BoxPaint {
    items: (PathItem | ImageItem)[];
    image?: BoxImageRequest;
    /** Set when the box cannot be vector; the caller draws it as a picture. */
    raster?: PdfExportDiagnosticCode;
}
export declare const SHADOW_REASON = "shadowAsPicture";
/** The box's own paint; `boxShadow` is the document's shadow (editor outlines excluded). */
export declare function paintBox(style: CSSStyleDeclaration, box: BoxGeometry, matrix: Matrix, clips: readonly PdfClip[], alpha: number, boxShadow: string, 
/** A cell of a `border-collapse: collapse` table: its borders straddle the box edges. */
collapsed?: boolean): BoxPaint;
//# sourceMappingURL=pdf-vector-box.d.ts.map