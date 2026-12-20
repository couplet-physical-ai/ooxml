import type { RibbonAnimationsIntent, RibbonAnimationsViewState } from '../render/index.js';
export type RibbonAnimationsRequestEvent = CustomEvent<RibbonAnimationsIntent>;
export interface PptxUiRibbonAnimationsElement extends HTMLElement {
    state: RibbonAnimationsViewState;
}
declare global {
    interface HTMLElementTagNameMap {
        'pptx-ui-ribbon-animations': PptxUiRibbonAnimationsElement;
    }
}
/** Controlled Animations chrome; slide edits, history and the pane stay with the host. */
export declare function definePptxRibbonAnimations(registry: CustomElementRegistry): void;
//# sourceMappingURL=ribbon-animations.d.ts.map