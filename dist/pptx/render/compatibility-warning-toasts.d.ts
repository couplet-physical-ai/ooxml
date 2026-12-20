/**
 * compatibility-warning-toasts.ts: turn `handler.getCompatibilityWarnings()`
 * output into the toast list a binding should show.
 *
 * Core's `PptxCompatibilityService` (and a handful of save-path modules that
 * report through it) already flags every markup pattern it silently drops or
 * approximates: unmodelled OOXML it round-trips only via `rawXml`, an
 * external image reference that can't be embedded, signatures stripped on
 * save, a chart's embedded workbook it couldn't write back to, and so on. No
 * binding read `getCompatibilityWarnings()` at all, so an author saving a
 * deck that quietly lost fidelity had no way to know from the UI.
 *
 * This module is deliberately just a lookup: it does not decide WHEN to call
 * `getCompatibilityWarnings()` (after load, after save, ...), only how to
 * turn whatever it returns into toast descriptors with translated copy.
 *
 * Framework-agnostic: no React, Vue, Angular, Svelte or DOM imports.
 */
import type { UpdateRefusalCode } from 'ooxml-core/collab';
/** The `PptxCompatibilityWarning` fields this module reads. Declared structurally. */
export interface CompatibilityWarningSource {
    readonly code: string;
    readonly severity: 'info' | 'warning';
    readonly slideId?: string;
    readonly elementId?: string;
}
export interface CompatibilityWarningToast {
    /** Stable per-code id, since toasts are deduped by code (see module docs). */
    readonly id: string;
    readonly code: string;
    readonly severity: 'info' | 'warning';
    readonly messageKey: string;
    /**
     * The message already translated, shown instead of looking `messageKey` up (a notice worded
     * outside the PowerPoint dictionary, such as the signature load notice).
     */
    readonly text?: string;
    /** `{{code}}` for the generic fallback key; `undefined` for a mapped code. */
    readonly params?: Readonly<Record<string, string>>;
    /**
     * Messages translated and joined (`pptx.compatibility.partSeparator`) into the `{{parts}}`
     * param of `messageKey`, for a summary built from counts (the PDF export notice).
     */
    readonly parts?: readonly ToastMessagePart[];
    /** Translated lines listed under a Details expander. */
    readonly details?: readonly ToastMessagePart[];
}
/** One translatable message of a toast. */
export interface ToastMessagePart {
    readonly key: string;
    readonly params?: Readonly<Record<string, string>>;
}
/**
 * Map `getCompatibilityWarnings()` output to the toast list a binding should
 * show, deduped by code.
 *
 * Core already dedupes exact repeats (same code + scope + ids), but a save
 * touching fifty images with the same unsupported payload still reports
 * fifty warnings sharing one code; surfacing fifty identical toasts would be
 * worse than surfacing none, so this collapses to one toast per code. The
 * FIRST warning for a code decides that toast's severity, matching how a
 * user reads a deduped list: the earliest (usually most encompassing) case.
 */
export declare function compatibilityWarningToasts(warnings: readonly CompatibilityWarningSource[]): CompatibilityWarningToast[];
/** A slide's own warnings, structurally. */
interface SlideWarningsSource {
    readonly id?: string;
    readonly warnings?: readonly (CompatibilityWarningSource & {
        readonly message?: string;
    })[];
}
/**
 * Watch the slides a binding adopts from a collaboration room for values a
 * peer sent that were left out (`COLLABORATION_REMOTE_VALUE_REJECTED`), or for a
 * picture or media file a peer could not share because it is too large
 * (`COLLABORATION_MEDIA_WITHHELD`) or this participant could not read from the
 * host's storage (`COLLABORATION_MEDIA_UNREADABLE`).
 * Returns a function to call with each newly adopted slide list: it gives the
 * toast to show when the list carries a rejection not reported before, and
 * `undefined` otherwise, so a dismissed toast only returns for new content.
 * Every binding adds the toast to its stack through its usual notice path.
 */
export declare function createRemoteValueNotifier(): (slides: readonly SlideWarningsSource[]) => CompatibilityWarningToast | undefined;
/** Every collaboration rejection warning `slides` carry. */
export declare function remoteValueWarnings(slides: readonly SlideWarningsSource[]): (CompatibilityWarningSource & {
    readonly message?: string;
})[];
/** Toast code of a refused collaboration update; one toast at a time, whatever the reason. */
export declare const COLLABORATION_REFUSED = "COLLABORATION_UPDATE_REFUSED";
/**
 * The toast that says why sharing stopped, when an update was refused (the collaboration session
 * controller's `refusal`). Every binding adds it to its notice stack through its usual path.
 */
export declare function collaborationRefusalToast(code: UpdateRefusalCode): CompatibilityWarningToast;
export {};
//# sourceMappingURL=compatibility-warning-toasts.d.ts.map