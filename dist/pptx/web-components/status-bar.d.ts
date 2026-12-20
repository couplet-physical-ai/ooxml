import type { OfficeStatusBarState } from '../../controls.js';
import type { StatusBarIntent, StatusBarViewState } from '../render/index.js';
export type StatusBarRequestEvent = CustomEvent<StatusBarIntent>;
export interface PptxUiStatusBarElement extends HTMLElement {
    state: StatusBarViewState;
}
declare global {
    interface HTMLElementTagNameMap {
        'pptx-ui-status-bar': PptxUiStatusBarElement;
    }
}
/** The pptx model (slide counter, views, i18n keys) resolved into the shared bar's state. */
export declare function officeStatusBarState(state: StatusBarViewState): OfficeStatusBarState;
/**
 * `pptx-ui-status-bar`: the shared `office-ui-status-bar` in controlled mode under its published
 * pptx contract. Hosts set a `StatusBarViewState` and own every effect; activation emits one
 * bubbling, composed `status-request` `{ id }`. The `collaboration` slot holds the host's
 * connection indicator.
 */
export declare function definePptxStatusBar(registry: CustomElementRegistry): void;
//# sourceMappingURL=status-bar.d.ts.map