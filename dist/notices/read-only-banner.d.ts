import { type PropertyValues } from 'lit';
import { OfficeElement } from '../base.js';
export interface OfficeReadOnlyBannerState {
    /** Why read-only is recommended; mirrored onto the host's `data-kind`. */
    kind: string | null;
    /** Translated reason. */
    message: string;
    /** Swap Edit anyway / Dismiss for the inline password form. */
    passwordPromptOpen?: boolean;
    /** Translated password error, or null. */
    passwordError?: string | null;
    /** Disables the form while a submitted password is checked. */
    checkingPassword?: boolean;
    labels?: {
        title?: string;
        editAnyway?: string;
        dismiss?: string;
        passwordLabel?: string;
        passwordPlaceholder?: string;
        unlock?: string;
        cancel?: string;
    };
}
export type OfficeReadOnlyBannerIntent = {
    id: 'editAnyway' | 'dismiss' | 'cancelPassword';
} | {
    id: 'submitPassword';
    password: string;
};
/**
 * `<office-ui-read-only-banner>`: controlled banner for "read-only recommended", which Word, Excel
 * and PowerPoint all show. The host owns the lock (Edit anyway, Dismiss, the password check); the
 * element owns the markup, the password form and its focus. Each activation emits
 * `office-read-only-request` with an {@link OfficeReadOnlyBannerIntent}. Text arrives translated;
 * the event name and test id prefix are static fields a product subclass may override.
 */
export declare class OfficeUiReadOnlyBanner extends OfficeElement {
    static requestEvent: string;
    static testIdPrefix: string;
    static styles: import("lit").CSSResult[];
    private model;
    get state(): OfficeReadOnlyBannerState;
    set state(value: OfficeReadOnlyBannerState);
    private promptWasOpen;
    private send;
    private get input();
    private onSubmit;
    protected willUpdate(): void;
    /** The password field takes focus when the prompt opens and is cleared when it closes. */
    protected updated(_changed: PropertyValues<this>): void;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineReadOnlyBanner: import("../index.js").Definer;
