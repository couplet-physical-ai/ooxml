/**
 * Read a mounted slide stage (any binding's) into a display list for vector PDF export. An
 * allow-list decides what is vector: element boxes (`pdf-vector-box.ts`), pictures, inline SVG
 * the shared converter accepts, and text. Anything else (filters, blend modes, masks, 3-D,
 * canvases, shadows, unusual fills) is captured as a picture of just that element, in paint
 * order, with its text kept as invisible, searchable text. The walk runs with the stage's CSS
 * transforms neutralised so text boxes are measured unrotated; each element's matrix is
 * reapplied when painting.
 */
import type { PdfFontSet } from 'ooxml-core/pdf/write';
import { type PdfExportDiagnostic, type PdfExportDiagnosticCode } from './pdf-export-diagnostics.js';
import type { DisplayItem } from './pdf-vector-display-list.js';
import { type IsolatedRasterBatchOptions } from './pdf-vector-raster-batch.js';
import type { RasterStrategyOptions } from './rasterize-element-strategy.js';
export interface CollectSlideOptions {
    canvasWidth: number;
    canvasHeight: number;
    fonts?: PdfFontSet;
    /** Device pixels per CSS px for element pictures. Default 2. */
    rasterScale?: number;
    html2canvasFallback?: RasterStrategyOptions['html2canvasFallback'];
    /** Editor chrome a binding marks its own way (beyond `data-export-ignore`). */
    ignoreElement?: (element: Element) => boolean;
    /** The most element pictures per slide before the whole slide is one picture. Default 32. */
    maxRasters?: number;
    /** The document's external font CSS, shared by every slide of one export. */
    externalFonts?: IsolatedRasterBatchOptions['externalFonts'];
}
export interface CollectedSlide {
    items: DisplayItem[];
    diagnostics: PdfExportDiagnostic[];
    /** Elements drawn as pictures of just themselves (effects, media frames). */
    pictures: number;
    /** Set when the whole slide must be drawn as one picture (with `items` as invisible text). */
    picture?: PdfExportDiagnosticCode;
}
/** Collect `stage` (mounted and laid out) for a `canvasWidth` x `canvasHeight` slide. */
export declare function collectSlide(stage: HTMLElement, options: CollectSlideOptions): Promise<CollectedSlide>;
//# sourceMappingURL=pdf-vector-collect.d.ts.map