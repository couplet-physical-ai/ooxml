/** A fixed-position popover hanging below a Home trigger; all open/close behaviour lives here. */
export interface HomePopup {
    readonly el: HTMLElement;
    readonly isOpen: boolean;
    /** The last activation inside the popup came from the keyboard (so focus should return). */
    readonly viaKeyboard: boolean;
    open(): void;
    close(focusTrigger?: boolean): void;
    toggle(): void;
    /** Re-measure after the content changed. */
    reposition(): void;
}
/**
 * `slot` wraps the trigger and owns the popup (so the popup stays inside the
 * customization-id wrapper); a press outside it, Escape, scrolling or a resize
 * closes or re-places the popup.
 */
export declare function createHomePopup(doc: Document, slot: HTMLElement, trigger: HTMLButtonElement, role: 'menu' | 'dialog', label: () => string, onChange: (open: boolean) => void): HomePopup;
//# sourceMappingURL=ribbon-home-popup.d.ts.map