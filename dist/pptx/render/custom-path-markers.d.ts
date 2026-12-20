import type { PptxElement } from 'ooxml-core/pptx';
/** Open, unfilled freeforms need an unclipped SVG stroke, including their ends. */
export declare function isArrowedCustomPath(element: PptxElement): boolean;
export interface CustomPathMarkers {
    markup: string;
    start: string | undefined;
    end: string | undefined;
}
/** Generated SVG only; all document-derived attribute values are escaped. */
export declare function buildCustomPathMarkers(element: PptxElement, stroke: string): CustomPathMarkers | undefined;
//# sourceMappingURL=custom-path-markers.d.ts.map