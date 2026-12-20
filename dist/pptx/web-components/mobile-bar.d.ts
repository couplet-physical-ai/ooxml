import type { MobileBarIntent, MobileBarViewState } from '../render/index.js';
export type MobileBarRequestEvent = CustomEvent<MobileBarIntent>;
export interface PptxUiMobileBarElement extends HTMLElement {
    state: MobileBarViewState;
}
declare global {
    interface HTMLElementTagNameMap {
        'pptx-ui-mobile-bar': PptxUiMobileBarElement;
    }
}
/**
 * The persistent phone bottom bar: Slides, Insert, Format, Comments and Notes.
 * Hosts keep every sheet and effect; each activation emits one bubbling, composed
 * `mobile-bar-request` intent. Everything disables with no slides, the open sheet
 * is `aria-pressed` with a top pill, and Notes is named "Toggle notes".
 */
export declare function definePptxMobileBar(registry: CustomElementRegistry): void;
//# sourceMappingURL=mobile-bar.d.ts.map