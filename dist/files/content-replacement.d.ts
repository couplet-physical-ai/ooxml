/**
 * Replacing the content of the open document, as an approved assistant edit does: one contract on
 * every editor element, and the one reading of when it must be refused.
 */
export interface ReplaceableContent {
    /**
     * Shows `bytes`, an edited copy of the open document, as a change of that document, where
     * `load()` opens another file: its name, storage, read-only flag and recovery data stay, the
     * document is left with unsaved changes, and no load event is fired. Rejects, with the document
     * as it was, when it is read-only, shared in a room that owns its content, still loading, or
     * was edited, replaced or unmounted while the bytes were read.
     */
    replaceContent(bytes: Uint8Array | ArrayBuffer): Promise<void>;
}
export declare const isReplacementRefusal: (cause: unknown) => boolean;
/** Throws the reason the content cannot be replaced now. */
export declare function assertReplaceable(state: {
    /** The document the bytes were made from is still the mounted one. */
    open: boolean;
    /** An edit came after the bytes were handed over. */
    changed?: boolean;
    readOnly?: boolean;
    /** A room owns the content and would replace it. */
    shared?: boolean;
}): void;
