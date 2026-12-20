import { type SignatureState, type SignatureSummary } from 'ooxml-core/pptx';
import type { CompatibilityWarningToast } from './compatibility-warning-toasts.js';
/**
 * How every PowerPoint surface (badge, status bar entry, info panel, signatures panel, load
 * notice) presents a deck's digital signatures. A deck reads as signed only when its signatures
 * verify; a signature part alone never does. Bindings map this descriptor onto their templates
 * and keep no status logic of their own.
 */
/** The colour family of a state: a binding maps it onto its own palette. */
export type SignatureTone = 'success' | 'caution' | 'danger' | 'neutral';
/** The icon of a state: a binding maps it onto its own icon set. */
export type SignatureIcon = 'shield-check' | 'shield-alert' | 'shield-x' | 'shield-question';
/** One signature as a signatures panel lists it. */
export interface SignatureStatusRow {
    /** The signature part, unique in the package: use it as the list key. */
    path: string;
    state: SignatureState;
    /** The state's short label, for the row's badge. */
    label: string;
    tone: SignatureTone;
    icon: SignatureIcon;
    /** The signer's common name, else the signature part's path. */
    signer: string;
    /** The full certificate subject, when it could be read. */
    subject?: string;
    issuer?: string;
    /** The signing time the signature claims, formatted for the locale. */
    signedAt?: string;
    /** ISO dates of the certificate's validity. */
    validFrom?: string;
    validTo?: string;
}
/** The whole deck's signature presentation in one locale. */
export interface SignatureStatusView {
    state: SignatureState;
    /** Signature parts are present: show the badge and the list (saving removes them). */
    present: boolean;
    /** The deck is shown as signed: every signature verified. */
    signed: boolean;
    /** A few words for a badge or status bar entry; empty for an unsigned deck. */
    label: string;
    /** A sentence for a tooltip, info panel or load notice; empty for an unsigned deck. */
    description: string;
    tone: SignatureTone;
    icon: SignatureIcon;
    count: number;
    rows: SignatureStatusRow[];
    /** The panel heading and captions, and the note that saving an edit removes the signatures. */
    heading: string;
    signerCaption: string;
    signedAtCaption: string;
    removedOnSave: string;
}
/** The signature presentation of a deck (`PptxData.signatures`, absent when unsigned). */
export declare function signatureStatusView(summary: SignatureSummary | undefined, locale: string | undefined): SignatureStatusView;
/** The id (and code) of the signature load notice in a binding's notice stack. */
export declare const SIGNATURE_NOTICE_ID = "SIGNATURE_STATE";
/**
 * The notice a binding shows when a signed deck loads: the state's description and the note that
 * saving an edit removes the signatures, already translated. Undefined for an unsigned deck. A
 * binding adds it to its notice stack and hides it once dismissed, until the next deck loads.
 */
export declare function signatureLoadNotice(view: SignatureStatusView): CompatibilityWarningToast | undefined;
//# sourceMappingURL=signature-status.d.ts.map