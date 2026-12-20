import { PdfVectorPage, type PdfFontSet } from 'ooxml-core/pdf/write';
import type { DisplayItem } from './pdf-vector-display-list.js';
export declare function paintSlide(items: readonly DisplayItem[], options: {
    canvasWidth: number;
    canvasHeight: number;
    pageWidth: number;
    pageHeight: number;
    fonts?: PdfFontSet;
}): {
    page: PdfVectorPage;
    diagnostics: import("ooxml-core/pdf/write").PdfSceneDiagnostic[];
};
//# sourceMappingURL=pdf-vector-paint.test-support.d.ts.map