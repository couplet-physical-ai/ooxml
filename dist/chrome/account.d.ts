import { OfficeElement } from '../base.js';
import { type OfficeProfile } from './account-profile.js';
/** A host-supplied signed-in person: shown instead of the local profile editor. */
export interface OfficeHostProfile {
    name: string;
    email?: string;
    organization?: string;
    /** An `https:` picture URL; anything else is ignored. */
    avatarUrl?: string;
    /** An `https:` link to manage the account; anything else is ignored. */
    manageUrl?: string;
    /** True when the host can sign the person out (the button fires `office-account-sign-out`). */
    canSignOut?: boolean;
}
export interface OfficeHostProfileLabels {
    heading: string;
    manage: string;
    signOut: string;
}
/**
 * `<office-ui-account>`: User Information with avatar, display name and avatar colour. Set or read
 * `profile`; edits emit `office-profile-change`. `slot="sign-in"` hosts a product sign-in flow;
 * the default slot holds product sections (theme, product information).
 */
export declare class OfficeUiAccount extends OfficeElement {
    static styles: import("lit").CSSResult[];
    private current;
    /** A host-supplied profile replaces the local editor with a read-only signed-in card. */
    hostProfile: OfficeHostProfile | undefined;
    hostLabels: OfficeHostProfileLabels;
    static properties: {
        hostProfile: {
            attribute: boolean;
        };
        hostLabels: {
            attribute: boolean;
        };
    };
    constructor();
    private renderHost;
    get profile(): OfficeProfile;
    set profile(value: OfficeProfile);
    private change;
    private onSwatchKey;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineAccount: import("../index.js").Definer;
