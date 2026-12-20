import type { VisioDocument, VisioPage, VisioShape } from 'ooxml-core/visio';
/** Render the temporary pose through the same geometry, paint, text and resource pipeline. */
export declare function createRotationPreview(model: VisioDocument, page: VisioPage, shape: VisioShape, source: SVGGElement): {
    element: SVGGElement;
    update(angle: number): void;
    dispose(): void;
};
