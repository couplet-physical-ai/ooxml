/** The `PptxData` fields this decision reads. Declared structurally. */
export interface ReadOnlyRecommendationSource {
    readonly modifyVerifier?: {
        readonly hashData?: string;
        readonly saltData?: string;
        readonly algorithmName?: string;
        /** Legacy algorithm ID extension; an alternate name-carrying attribute. */
        readonly algIdExt?: string;
        /**
         * Legacy CryptoAPI ALG_SID hash identifier. PowerPoint's own "Set
         * Password to Modify" writes ONLY this (no `algorithmName`), so it must
         * be checked to recognise a real PowerPoint-authored verifier as
         * checkable; see `resolveModifyVerifierAlgorithmName` (`ooxml-core/pptx`).
         */
        readonly cryptAlgorithmSid?: number;
    };
    readonly customProperties?: ReadonlyArray<{
        readonly name: string;
        readonly value: string;
        readonly type?: string;
    }>;
}
export type ReadOnlyRecommendationKind = 'modifyVerifier' | 'markedFinal' | null;
export interface ReadOnlyRecommendation {
    readonly kind: ReadOnlyRecommendationKind;
    /** i18n key for the banner/toast a binding shows for this recommendation. */
    readonly messageKey: string;
    /** Whether a binding's "read-only" toggle should default to on. */
    readonly defaultReadOnly: boolean;
    /**
     * Whether lifting this recommendation requires a correct password, rather
     * than a plain "Edit anyway". True only for a `modifyVerifier` that carries
     * a hash this viewer can actually check (`hashData` plus a resolvable
     * algorithm, see `checkModifyPassword`; `saltData` is optional and NOT
     * required, a missing salt is still checkable). "Mark as Final" is purely
     * advisory and never requires one, and a `modifyVerifier` with no hash at
     * all, or naming an algorithm this viewer does not implement, cannot be
     * verified either way, so both fall back to the plain "Edit anyway" a
     * binding already had.
     */
    readonly requiresPassword: boolean;
}
/** Whether `_MarkAsFinal` is set in the deck's custom properties. */
export declare function isMarkedAsFinal(customProperties: ReadOnlyRecommendationSource['customProperties']): boolean;
/**
 * Whether a loaded deck recommends opening read-only, and why.
 *
 * `modifyVerifier` takes priority over "Mark as Final": a password-protected
 * deck cannot be saved back over the original without the password even if
 * the user dismisses the recommendation, while "Mark as Final" is purely
 * advisory (PowerPoint's own "Edit Anyway" button removes it), so the
 * stronger signal is the one a binding should lead with when a deck somehow
 * carries both.
 */
export declare function readOnlyRecommendation(data: ReadOnlyRecommendationSource | undefined): ReadOnlyRecommendation;
//# sourceMappingURL=read-only-recommendation.d.ts.map