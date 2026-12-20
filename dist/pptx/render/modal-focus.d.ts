/** Framework-neutral keyboard focus management for modal dialogs. */
export { MODAL_FOCUSABLE_SELECTOR, modalActiveElement, modalFocusableElements, } from '../../dialog/focus.js';
export interface ModalFocusOptions {
    /** Element that should receive initial focus. Defaults to the first control. */
    initialFocus?: HTMLElement | null;
    /** Invoked after Escape is consumed. */
    onEscape?: () => void;
    /** Restore focus to the opener when the manager is released. */
    restoreFocus?: boolean;
    /**
     * Which keys the modal handles. `document` (the default) owns the whole keyboard, for a modal
     * that covers the page. `panel` handles only keys pressed inside the panel, for a surface that
     * covers just its editor and leaves the page around it usable.
     */
    keyScope?: 'document' | 'panel';
}
/**
 * Moves focus into a modal, traps Tab within it, handles Escape, and returns
 * focus to the opener on cleanup. The caller owns visibility and teardown.
 */
export declare function activateModalFocus(panel: HTMLElement, options?: ModalFocusOptions): () => void;
//# sourceMappingURL=modal-focus.d.ts.map