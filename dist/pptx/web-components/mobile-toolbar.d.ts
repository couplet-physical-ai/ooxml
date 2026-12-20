import type { MobileToolbarIntent, MobileToolbarViewState } from '../render/index.js';
export type MobileToolbarRequestEvent = CustomEvent<MobileToolbarIntent>;
export interface PptxUiMobileToolbarElement extends HTMLElement {
    state: MobileToolbarViewState;
}
declare global {
    interface HTMLElementTagNameMap {
        'pptx-ui-mobile-toolbar': PptxUiMobileToolbarElement;
    }
}
/**
 * The compact phone top toolbar: Menu, Undo, Redo, an optional AI toggle, Save,
 * Present and Share. Hosts keep the menu sheet, history, save, present and share
 * dialog; each activation emits one bubbling, composed `mobile-toolbar-request`
 * intent. Host-owned controls (a collaboration indicator, or an AI mount point
 * when the host draws its own toggle) go in the `ai` and `collaboration` slots,
 * which hide together with the editing-only buttons.
 */
export declare function definePptxMobileToolbar(registry: CustomElementRegistry): void;
//# sourceMappingURL=mobile-toolbar.d.ts.map