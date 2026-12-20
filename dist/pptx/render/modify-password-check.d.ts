import type { PptxModifyVerifier } from 'ooxml-core/pptx';
export type ModifyPasswordCheckResult = {
    readonly ok: true;
} | {
    readonly ok: false;
    readonly reason: 'wrong-password' | 'unsupported-algorithm';
};
/**
 * Check a candidate password against `verifier`.
 *
 * The algorithm check goes through `resolveModifyVerifierAlgorithmName`
 * (`ooxml-core/pptx`), not a bare `verifier.algorithmName` read: PowerPoint's
 * own "Set Password to Modify" writes ONLY `cryptAlgorithmSid` (no
 * `algorithmName` attribute at all), so a bare read here would report every
 * real PowerPoint-authored modify password as unsupported, exactly the same
 * mistake `ReadOnlyRecommendation.requiresPassword` would make without the
 * same resolver, which is the whole reason this function exists to check the
 * password `requiresPassword` promised was checkable.
 *
 * Returns `{ ok: false, reason: 'unsupported-algorithm' }` both when the
 * verifier is missing the pieces needed to run the check at all (mirrors
 * `requiresPassword`, but this function stays defensive against being called
 * directly) and when core's verifier throws trying to compute the digest
 * (an algorithm this viewer's Web Crypto binding does not support).
 *
 * A missing `saltData` is NOT one of those pieces: `p:modifyVerifier`'s
 * `saltData` attribute is optional (ECMA-376 19.2.1.22), and core's
 * `verifyModifyPassword` treats an absent salt as a zero-length one and runs
 * the same hash derivation, so a salt-less verifier is checkable here too.
 * See `verifyModifyPassword`'s module doc comment ("Salt-less verifiers") in
 * `ooxml-core/pptx` for the ECMA-376/[MS-OFFCRYPTO] citation; that comment
 * also documents a COM-confirmed surprise worth knowing before assuming this
 * mirrors PowerPoint: real PowerPoint's own "Set Password to Modify" check
 * rejects EVERY password (including the mathematically correct one) for a
 * salt-less verifier, so this function is deliberately MORE permissive than
 * PowerPoint's own implementation, not a reproduction of it.
 */
export declare function checkModifyPassword(verifier: PptxModifyVerifier | undefined, password: string): Promise<ModifyPasswordCheckResult>;
//# sourceMappingURL=modify-password-check.d.ts.map