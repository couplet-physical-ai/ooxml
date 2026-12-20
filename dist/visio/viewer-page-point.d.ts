import type { VisioPage } from 'ooxml-core/visio';
/** Client coordinates projected into physical SVG page inches. */
export declare function pagePoint(svg: SVGSVGElement, page: VisioPage, event: Pick<MouseEvent, 'clientX' | 'clientY'>, options?: {
    snap?: boolean;
    bounded?: boolean;
}): import("ooxml-core/visio/ui").VisioDrawingPoint | undefined;
