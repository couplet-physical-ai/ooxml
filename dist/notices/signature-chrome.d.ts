import type { signature } from 'ooxml-core/opc';
import { type OfficeUiSignatureStatus } from './signature-status.js';
/**
 * The status bar badge and the load notice a product shows for an opened document's signatures.
 * `update` is called with every render: a new summary (another document) shows the notice again
 * after Dismiss; the same summary keeps it dismissed. Both elements stay hidden for an unsigned
 * document. View signatures and the badge call `open` (the product's Info page); while that page
 * is unavailable (`setActivatable(false)`, a hidden File tab) both still show the verification
 * state but open nothing.
 */
export interface SignatureChrome {
    /** `office-ui-signature-status` for the status bar's default slot. */
    readonly badge: OfficeUiSignatureStatus;
    /** The `notice` variant, placed under the ribbon. */
    readonly notice: OfficeUiSignatureStatus;
    update(summary: signature.SignatureSummary | undefined, locale: string): void;
    /** False renders the badge and notice non-interactive (no View signatures); true restores them. */
    setActivatable(activatable: boolean): void;
}
/** The Info page's list of signatures: one `panel` element, or nothing for an unsigned document. */
export declare function signaturePanel(doc: Document, summary: signature.SignatureSummary | undefined, locale: string): HTMLElement[];
export declare function createSignatureChrome(doc: Document, open: () => void): SignatureChrome;
