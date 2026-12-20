import type { RibbonTransitionsIntent, RibbonTransitionsViewState } from '../render/index.js';
export type RibbonTransitionsRequestEvent = CustomEvent<RibbonTransitionsIntent>;
export interface PptxUiRibbonTransitionsElement extends HTMLElement {
    state: RibbonTransitionsViewState;
}
declare global {
    interface HTMLElementTagNameMap {
        'pptx-ui-ribbon-transitions': PptxUiRibbonTransitionsElement;
    }
}
/** Controlled Transitions chrome; slide edits, history and preview timing stay with the host. */
export declare function definePptxRibbonTransitions(registry: CustomElementRegistry): void;
//# sourceMappingURL=ribbon-transitions.d.ts.map