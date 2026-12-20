import type { VisioDrawingBounds } from 'ooxml-core/visio/ui';
/** Plain browser input, separate from the saved SVG text and its layout. */
export declare function createTextDraft(viewport: HTMLElement, svg: SVGSVGElement, bounds: VisioDrawingBounds, apply: () => void, cancel: () => void): {
    element: HTMLElement;
    input: HTMLTextAreaElement;
    error: HTMLParagraphElement;
    setBusy(busy: boolean): void;
    dispose(): void;
};
