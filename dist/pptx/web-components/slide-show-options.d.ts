import type { PptxPresentationProperties } from 'ooxml-core/pptx';
import type { SlideShowOptionId } from '../render/index.js';
export interface PptxUiSlideShowOptionsElement extends HTMLElement {
    presentationProperties: PptxPresentationProperties | undefined;
    labels: Partial<Record<SlideShowOptionId, string>>;
    disabled: boolean;
}
export type SlideShowOptionsChangeEvent = CustomEvent<Partial<PptxPresentationProperties>>;
/** Controlled ribbon options. The host owns document edits, history and persistence. */
export declare function definePptxSlideShowOptions(registry: CustomElementRegistry): void;
//# sourceMappingURL=slide-show-options.d.ts.map