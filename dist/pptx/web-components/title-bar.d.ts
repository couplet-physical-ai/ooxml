import type { OfficeTitleBarState } from '../../controls.js';
import type { TitleBarEventDetails, TitleBarPlacement, TitleBarSearchDetail, TitleBarViewState } from '../render/index.js';
export type TitleBarEvent<K extends keyof TitleBarEventDetails> = CustomEvent<TitleBarEventDetails[K]>;
export type TitleBarCommandSearchEvent = CustomEvent<TitleBarSearchDetail>;
export interface PptxUiTitleBarElement extends HTMLElement {
    state: TitleBarViewState | undefined;
    placement: TitleBarPlacement;
}
declare global {
    interface HTMLElementTagNameMap {
        'pptx-ui-title-bar': PptxUiTitleBarElement;
    }
}
/** The pptx model (gating, catalogue, i18n keys) resolved into the shared element's state. */
export declare function officeTitleBarState(state: TitleBarViewState, placement: TitleBarPlacement): OfficeTitleBarState;
/**
 * `pptx-ui-title-bar`: the shared `office-ui-title-bar` under its published pptx contract.
 * Hosts set a `TitleBarViewState`; the alias resolves gating, catalogue and translations and
 * keeps the events (`toggle-autosave`, `save`, `undo`, `redo`, `quick-command`,
 * `command-search`) and hooks (`[data-pptx-title-bar]`, `[data-pptx-quick-access="below"]`).
 * Named slots `collaboration` and `account` hold host-owned parts.
 */
export declare function definePptxTitleBar(registry: CustomElementRegistry): void;
//# sourceMappingURL=title-bar.d.ts.map