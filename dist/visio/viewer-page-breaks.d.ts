import type { VisioPageBreaks } from 'ooxml-core/visio/ui';
/**
 * View > Page Breaks: dashed lines where printed sheets split the page. The overlay is viewer
 * chrome in page inches (the paper's viewBox), never document content, and is not exported.
 */
export declare function drawPageBreaks(svg: SVGSVGElement, breaks: VisioPageBreaks | undefined): void;
