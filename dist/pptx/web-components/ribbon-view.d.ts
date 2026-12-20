import type { RibbonViewIntent, RibbonViewState } from '../render/index.js';
export type RibbonViewRequestEvent = CustomEvent<RibbonViewIntent>;
export interface PptxUiRibbonViewElement extends HTMLElement {
    state: RibbonViewState;
}
declare global {
    interface HTMLElementTagNameMap {
        'pptx-ui-ribbon-view': PptxUiRibbonViewElement;
    }
}
/** Controlled View chrome; viewer options, history and navigation stay with the host. */
export declare function definePptxRibbonView(registry: CustomElementRegistry): void;
//# sourceMappingURL=ribbon-view.d.ts.map