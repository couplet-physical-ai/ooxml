/**
 * The public `exportSlidesVectorPdf` (see `pdf-vector-export.ts`). The vector PDF writer loads on
 * first use, so importing the viewer or its export helpers does not download it.
 */
import type { VectorPdfExportOptions, VectorPdfExportResult } from './pdf-vector-export.js';
export type { MountedPdfSlide, VectorPdfExportOptions, VectorPdfExportResult, VectorPdfSlideReport, } from './pdf-vector-export.js';
export declare function exportSlidesVectorPdf(options: VectorPdfExportOptions): Promise<VectorPdfExportResult>;
//# sourceMappingURL=pdf-vector-export-entry.d.ts.map