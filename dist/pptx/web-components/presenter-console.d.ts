import type { PresenterConsoleIntent, PresenterConsoleViewState } from '../render/index.js';
export type PresenterConsoleRequestEvent = CustomEvent<PresenterConsoleIntent>;
export interface PptxUiPresenterConsoleElement extends HTMLElement {
    state: PresenterConsoleViewState;
}
declare global {
    interface HTMLElementTagNameMap {
        'pptx-ui-presenter-console': PptxUiPresenterConsoleElement;
    }
}
/**
 * The presenter console's control strip, rendered from the shared
 * `PRESENTER_CONSOLE_CONTROLS` inventory with its `data-pptx-presenter-control`
 * ids. `state.active` lists the toggles that read as on (which also swaps a
 * control's active icon and label) and `state.disabled` the inert ones; derive
 * both with `presenterConsoleViewState`; `state.controls`, when given, limits
 * the strip to those slots (the phone console's ink tools). Each activation
 * emits one bubbling, composed `presenter-console-request` intent with the
 * control id. The host carries `data-pptx-presenter-toolbar` and
 * `data-pptx-presenter-strip`.
 */
export declare function definePptxPresenterConsole(registry: CustomElementRegistry): void;
//# sourceMappingURL=presenter-console.d.ts.map