import type { PptxCoreProperties, PptxSlide } from 'ooxml-core/pptx';
/** Live document statistics derived from the editable slide model. */
export interface DocumentStatistics {
    slideCount: number;
    hiddenSlideCount: number;
    noteCount: number;
    elementCount: number;
    wordCount: number;
    paragraphCount: number;
    created: string | undefined;
    modified: string | undefined;
    revision: string | undefined;
    lastModifiedBy: string | undefined;
}
export declare function countWords(text: string | undefined): number;
/** Compute current counts rather than trusting potentially stale app.xml totals. */
export declare function computeDocumentStatistics(slides: readonly PptxSlide[], coreProperties: PptxCoreProperties | undefined): DocumentStatistics;
//# sourceMappingURL=document-statistics.d.ts.map