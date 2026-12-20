import { type DocumentStorage } from 'ooxml-core/embedding';
export interface RecoveryEntry {
    name: string;
    savedAt: number;
    bytes: Uint8Array;
    requiresCopy?: boolean;
}
export interface RecoveryStore {
    get(name: string): Promise<RecoveryEntry | undefined>;
    put(entry: RecoveryEntry): Promise<void>;
    delete(name: string): Promise<void>;
    /** Compare and write in a single transaction where the backing store supports it. */
    replace?(name: string, expected?: RecoveryEntry, next?: RecoveryEntry): Promise<boolean>;
}
type RecoveryVersion = Pick<RecoveryEntry, 'bytes' | 'savedAt'>;
export declare function sameRecoveryVersion(current: RecoveryVersion | undefined, expected: RecoveryVersion | undefined): boolean;
/** A filename alone cannot identify a recovery copy. Only overwrite or clear the version
 * this editor wrote or restored. Keep for later leaves an unrelated version untouched. */
export declare class RecoverySlot {
    #private;
    accept(entry: RecoveryEntry): void;
    replace(store: RecoveryStore, name: string, next?: RecoveryEntry): Promise<boolean>;
}
export declare function replaceRecovery(store: RecoveryStore, name: string, expected?: RecoveryEntry, next?: RecoveryEntry): Promise<boolean>;
export declare function indexedDbRecoveryStore(databaseName: string, storeName: string, factory?: IDBFactory): RecoveryStore | undefined;
export declare function storageRecoveryStore(storage: DocumentStorage | null | undefined): RecoveryStore | undefined;
export {};
