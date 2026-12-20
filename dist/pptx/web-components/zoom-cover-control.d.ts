import type { PptxElement, ZoomPptxElement } from 'ooxml-core/pptx';
export interface ZoomCoverControlState {
    element: PptxElement | undefined;
    translate: (key: string) => string;
    disabled?: boolean | undefined;
}
export type ZoomCoverPatch = Partial<Pick<ZoomPptxElement, 'zoomImageType' | 'imageData' | 'imagePath' | 'summaryTargets'>>;
export type ZoomCoverPatchEvent = CustomEvent<ZoomCoverPatch>;
export interface PptxUiZoomCoverElement extends HTMLElement {
    state: ZoomCoverControlState;
}
declare global {
    interface HTMLElementTagNameMap {
        'pptx-ui-zoom-cover': PptxUiZoomCoverElement;
    }
}
export declare function definePptxZoomCover(registry: CustomElementRegistry): void;
//# sourceMappingURL=zoom-cover-control.d.ts.map