import { type PropertyValues } from 'lit';
import { OfficeElement } from '../base.js';
/** Toasts rendered before the rest collapse into a "+N" count. */
export declare const OFFICE_TOAST_VISIBLE_LIMIT = 5;
export interface OfficeToast {
    readonly id: string;
    /** Machine-readable code, mirrored to `data-code`. */
    readonly code?: string;
    readonly severity: 'info' | 'warning';
    /** Translated message. */
    readonly message: string;
    /** Translated lines shown under a collapsed Details expander. */
    readonly details?: readonly string[];
}
export interface OfficeToastsState {
    toasts: readonly OfficeToast[];
    /** Extra toasts a host already trimmed off the list it passes. */
    overflowCount?: number;
    labels?: {
        title?: string;
        dismissAll?: string;
        dismiss?: string;
        details?: string;
    };
}
/**
 * `<office-ui-toasts>`: a stack of load or compatibility notices. Toasts never auto-hide;
 * dismissal is the host's decision through `office-toasts-request` `{ id: 'dismissAll' }` or
 * `{ id: 'dismiss', toastId }`. The host positions the element. Hidden when empty. Text arrives
 * already translated; the event name and test id prefix are static fields a product subclass
 * may override.
 */
export declare class OfficeUiToasts extends OfficeElement {
    static requestEvent: string;
    static testIdPrefix: string;
    static styles: import("lit").CSSResult[];
    private model;
    get state(): OfficeToastsState;
    set state(value: OfficeToastsState);
    protected willUpdate(_changed: PropertyValues<this>): void;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineToasts: import("../index.js").Definer;
