/**
 * The file-level dialogs the building blocks never mount (Password Protection, Document
 * Properties, Font Embedding, Digital Signatures) as action groups. The decisions are the shared
 * `building-block-*` modules; each group only binds them to the session's gating and request
 * completion, and to a small port the binding implements over its own state.
 *
 * @module render/building-blocks/groups/file-dialog-groups
 */
import type { PptxCustomProperty, SignatureSummary } from 'ooxml-core/pptx';
import { type DocumentPropertiesSnapshot, type DocumentPropertiesUpdate } from '../../building-block-document-properties.js';
import { describeFontEmbeddingState } from '../../building-block-font-embedding.js';
import { type PasswordProtectionInput } from '../../building-block-password.js';
export interface PasswordProtectionPort {
    /** The protections as the binding knows them now. */
    input(): PasswordProtectionInput;
    customProperties(): readonly PptxCustomProperty[];
    /** Set (a password) or clear (null) the open password the next save encrypts with. */
    applyOpenPassword(password: string | null): void;
    applyCustomProperties(next: PptxCustomProperty[]): void;
    markDirty(): void;
}
export declare const passwordProtectionGroup: import("../index.js").BuildingBlockActionGroup<"passwordProtection", PasswordProtectionPort>;
export interface DocumentPropertiesPort {
    current(): DocumentPropertiesSnapshot;
    /** Store the changed parts (history and dirty as the bundled dialog's OK). */
    applyUpdate(update: DocumentPropertiesUpdate): void;
}
export declare const documentPropertiesGroup: import("../index.js").BuildingBlockActionGroup<"documentProperties", DocumentPropertiesPort>;
export interface FontEmbeddingPort {
    /** What `describeFontEmbeddingState` reads, now. */
    input(): Parameters<typeof describeFontEmbeddingState>[0];
    /** Keep (true) or strip (false) the embedded fonts on save. */
    apply(enabled: boolean): void;
    markDirty(): void;
}
export declare const fontEmbeddingGroup: import("../index.js").BuildingBlockActionGroup<"fontEmbedding", FontEmbeddingPort>;
export interface DigitalSignaturesPort {
    /** The loaded deck's verified signatures (`PptxData.signatures`), absent when unsigned. */
    summary(): SignatureSummary | undefined;
    /** The loaded package's bytes, which the signatures are read from. */
    content(): ArrayBuffer | Uint8Array | null | undefined;
    markDirty(): void;
}
export declare const digitalSignaturesGroup: import("../index.js").BuildingBlockActionGroup<"digitalSignatures", DigitalSignaturesPort>;
//# sourceMappingURL=file-dialog-groups.d.ts.map