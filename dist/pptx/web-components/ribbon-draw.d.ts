import type { RibbonDrawIntent, RibbonDrawViewState } from '../render/index.js';
export type RibbonDrawRequestEvent = CustomEvent<RibbonDrawIntent>;
export interface PptxUiRibbonDrawElement extends HTMLElement {
    state: RibbonDrawViewState;
}
declare global {
    interface HTMLElementTagNameMap {
        'pptx-ui-ribbon-draw': PptxUiRibbonDrawElement;
    }
}
/** Controlled inking chrome, distinct from document gestures and history. */
export declare function definePptxRibbonDraw(registry: CustomElementRegistry): void;
//# sourceMappingURL=ribbon-draw.d.ts.map