import { nothing } from 'lit';
import { signature as opcSignature } from 'ooxml-core/opc';
import { OfficeElement } from '../base.js';
type SignatureSummary = opcSignature.SignatureSummary;
/** How the element draws a summary: a status bar entry, a load notice or an info panel. */
export type OfficeSignatureStatusVariant = 'badge' | 'notice' | 'panel';
/**
 * `<office-ui-signature-status>`: a document's digital signature state, as Word, Excel and Visio
 * show it. `summary` is the `SignatureSummary` a load returned (`signature` of `ooxml-core/opc`); `locale` picks
 * the shared wording of `ooxml-core/i18n` (`signatureStateText`), so the products never describe a
 * state differently. Only `verified` reads "Signed": a signature that does not verify is shown as
 * invalid or not verified. Hidden while `summary` is absent or `unsigned`. The state is mirrored to
 * the host's `data-state`.
 *
 * `variant`: `badge` (default) is a status bar button that emits `office-signature-activate`;
 * `notice` is a load message bar with View signatures (`office-signature-activate`) and Dismiss
 * (`office-signature-dismiss`); `panel` lists every signature with its signer and signing time for
 * an info page. Event names are static fields a product subclass may override.
 *
 * `no-activate` keeps the state on screen but drops what it would open: the badge is plain text
 * and the notice has no View signatures (Dismiss stays). A product sets it while the page the
 * badge opens is unavailable, for example when a host hid the File tab.
 */
export declare class OfficeUiSignatureStatus extends OfficeElement {
    static activateEvent: string;
    static dismissEvent: string;
    static styles: import("lit").CSSResult[];
    static properties: {
        summary: {
            attribute: boolean;
        };
        locale: {
            type: StringConstructor;
        };
        variant: {
            type: StringConstructor;
            reflect: boolean;
        };
        noActivate: {
            type: BooleanConstructor;
            reflect: true;
            converter: {
                fromAttribute: (value: string | null) => boolean;
                toAttribute: (value: unknown) => string | null;
            };
            attribute: string;
        };
    };
    summary: SignatureSummary | undefined;
    locale: string;
    variant: OfficeSignatureStatusVariant;
    noActivate: boolean;
    constructor();
    protected willUpdate(): void;
    private send;
    private entry;
    protected render(): typeof nothing | import("lit").TemplateResult<1>;
}
export declare const defineSignatureStatus: import("../index.js").Definer;
declare global {
    interface HTMLElementTagNameMap {
        'office-ui-signature-status': OfficeUiSignatureStatus;
    }
}
export {};
