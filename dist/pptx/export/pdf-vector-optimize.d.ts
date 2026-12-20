import type { PdfImageResource } from 'ooxml-core/pdf/write';
import type { DisplayItem } from './pdf-vector-display-list.js';
/** Pictures already optimized in this export, with the largest size each one is good for. */
export type OptimizedImages = Map<PdfImageResource, {
    width: number;
    height: number;
    resource: PdfImageResource;
}>;
/**
 * Save as PDF > Optimize for > Minimum size: downsample and recompress the pictures of a slide to
 * 150 ppi at the size they are drawn (the core writer's `optimizePdfPicture`, also used by the
 * headless export). The drawn size includes the scale of the item's matrix (a resized group). A
 * picture that is used at several places is encoded again only when a later one is drawn larger;
 * never upscaled. `cache` is per export so repeated pictures are not re-encoded.
 */
export declare function optimizeSlideImages(items: readonly DisplayItem[], cache: OptimizedImages, 
/** The page's document: its canvas encodes the JPEGs (the Node-only encoder cannot run in a browser). */
doc?: Document): Promise<number>;
//# sourceMappingURL=pdf-vector-optimize.d.ts.map