import { type GlossaryEntry } from 'ooxml-core/docx';
/**
 * A host's store for building blocks shared by every document (Word's Building Blocks.dotx), such
 * as a profile's preference store. Values are JSON-compatible; nothing is stored without one.
 */
export interface WordBuildingBlocksStore {
    read(): unknown | Promise<unknown>;
    write(value: unknown): void | Promise<void>;
}
/** The shared building blocks of one editor: loaded from the host's store and written back. */
export declare class SharedBuildingBlocks {
    #private;
    readonly changed: () => void;
    constructor(changed: () => void);
    get store(): WordBuildingBlocksStore | undefined;
    /** Uses `store` from now on and reads its entries; none clears the shared entries. */
    set store(store: WordBuildingBlocksStore | undefined);
    entries(): readonly GlossaryEntry[];
    /** Reads the store (once per store; `force` re-reads, as the Organizer does when it opens). */
    load(force?: boolean): Promise<void>;
    /** Adds or replaces an entry (same name, gallery and category) and writes the store. */
    save(entry: GlossaryEntry): Promise<void>;
    remove(key: string): Promise<void>;
}
