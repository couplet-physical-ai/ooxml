import { type PropertyValues } from 'lit';
import { OfficeElement, type OfficeMessageBarState } from '../controls.js';
import { type VbaTranslate, type VbaUiStrings } from './strings/index.js';
import type { VbaTrustModel } from './types.js';
/** The trust bar's events, by what the user did. */
export declare const VBA_TRUST_EVENTS: {
    readonly enable: 'office-vba-trust-enable';
    readonly dismiss: 'office-vba-trust-dismiss';
    readonly details: 'office-vba-trust-details';
};
/** The message bar state for a trust model: who may enable, and the wording. */
export declare function vbaTrustBarState(model: VbaTrustModel, t: VbaTranslate): OfficeMessageBarState;
/**
 * `<office-ui-vba-trust-bar>`: the message bar a document with macros opens under, built on
 * `<office-ui-message-bar>`. `model` ({@link VbaTrustModel}) picks the variant: macros disabled
 * and a signed project from an untrusted publisher offer Enable Content; a suspicious project and
 * a file from an untrusted source never do (the red bar). Details opens a panel that lists what
 * would run on its own once content is enabled (`model.autoExec`); Escape closes it. Events:
 * `office-vba-trust-enable`, `office-vba-trust-dismiss` (the close button) and
 * `office-vba-trust-details` `{ open }`. The host decides what enabling does and when the bar
 * goes away. Captions come from `locale` (and a `strings` override).
 */
export declare class OfficeUiVbaTrustBar extends OfficeElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        model: {
            attribute: boolean;
        };
        locale: {
            type: StringConstructor;
        };
        strings: {
            attribute: boolean;
        };
        detailsOpen: {
            attribute: boolean;
        };
    };
    model: VbaTrustModel;
    locale: string;
    strings: Partial<VbaUiStrings> | null;
    detailsOpen: boolean;
    constructor();
    /** Bring a blocked Run command to the consent control, or to Details on a blocked file. */
    focusConsent(): void;
    private toggleDetails;
    private onRequest;
    private onKey;
    protected willUpdate(changed: PropertyValues<this>): void;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineVbaTrustBar: import("../index.js").Definer;
