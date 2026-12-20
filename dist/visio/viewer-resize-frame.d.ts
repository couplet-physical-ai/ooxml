import type { VisioPage } from 'ooxml-core/visio';
import { type VisioResizeFrame } from 'ooxml-core/visio/ui';
/** A bounds preview, leaving the saved shape content visible until source acceptance. */
export declare function createResizeFrame(svg: SVGSVGElement, page: VisioPage, frame: VisioResizeFrame, scale: number, shapeId: string): {
    element: SVGGElement;
    rectangle: SVGRectElement;
    update: (frame: VisioResizeFrame) => void;
    dispose: () => void;
};
