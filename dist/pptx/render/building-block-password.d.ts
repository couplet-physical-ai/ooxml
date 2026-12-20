import type { PptxCustomProperty } from 'ooxml-core/pptx';
import { type BuildingBlockResult } from './building-block-actions.js';
import { type ReadOnlyRecommendation } from './read-only-recommendation.js';
/**
 * Framework-free password-protection workflow of a host-owned shell: what the deck is protected
 * with, and the operations that change it. Stored passwords are never part of the state.
 */
/** Open passwords shorter than this are refused (the bundled dialog's rule). */
export declare const MIN_OPEN_PASSWORD_LENGTH = 4;
/** The bundled dialog's checks (the shared `validatePasswordPair`), as operation result codes. */
export declare function validateOpenPassword(password: string, confirmation: string): BuildingBlockResult;
/** What the deck is protected with, as state only (never a password or hash). */
export interface PasswordProtectionState {
    /** Saving encrypts the file with an open password set in this session. */
    openPassword: boolean;
    /** The loaded deck carries a modify password (`p:modifyVerifier` with a hash). */
    modifyPassword: boolean;
    /** The loaded deck asks to be opened read-only (a modify verifier or Mark as Final). */
    readOnlyRecommended: boolean;
    /** The deck is marked as final (`_MarkAsFinal`). */
    markedFinal: boolean;
    /**
     * Which protections the operations can change. A modify password and the read-only
     * recommendation are only reported: the viewer has no way to write them, it preserves what the
     * deck arrived with.
     */
    supported: {
        openPassword: true;
        markedFinal: true;
        modifyPassword: false;
        readOnlyRecommended: false;
    };
}
export interface PasswordProtectionInput {
    openPasswordSet: boolean;
    recommendation: Pick<ReadOnlyRecommendation, 'kind'>;
    hasModifyVerifier: boolean;
    customProperties: readonly PptxCustomProperty[] | undefined;
}
export declare function describePasswordProtection(input: PasswordProtectionInput): PasswordProtectionState;
/** The custom properties with Mark as Final switched on or off (`undefined` when nothing changes). */
export declare function markAsFinalProperties(customProperties: readonly PptxCustomProperty[], final: boolean): PptxCustomProperty[] | undefined;
export interface PasswordProtectionActions {
    /** The current protections (state only). */
    state: PasswordProtectionState;
    /** Encrypt on save with this open password (validated like the bundled dialog). */
    setOpenPassword: (password: string, confirmation: string) => BuildingBlockResult;
    /** Save without an open password. */
    clearOpenPassword: () => BuildingBlockResult;
    /** Mark or unmark the deck as final. */
    setMarkedFinal: (final: boolean) => BuildingBlockResult;
    /**
     * Not supported: the viewer cannot write a modify password or the read-only recommendation.
     * Always refused with `unsupported` (or the permission code when the deck is not editable).
     */
    setModifyPassword: (password: string | null) => BuildingBlockResult;
}
export interface PasswordProtectionActionsInput {
    state: PasswordProtectionState;
    customProperties: () => readonly PptxCustomProperty[];
    /** The permission check, run again at every operation. */
    refuse: () => BuildingBlockResult | undefined;
    applyOpenPassword: (password: string | null) => void;
    applyCustomProperties: (next: PptxCustomProperty[]) => void;
    /** The deck changed (the saved file will differ). */
    markDirty: () => void;
    /** The workflow finished successfully (closes the pending request). */
    complete: (result: BuildingBlockResult) => BuildingBlockResult;
}
export declare function buildPasswordProtectionActions(input: PasswordProtectionActionsInput): PasswordProtectionActions;
//# sourceMappingURL=building-block-password.d.ts.map