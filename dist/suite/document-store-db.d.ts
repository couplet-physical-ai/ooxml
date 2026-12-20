import type { SuiteCloudSource, SuiteDocument, SuiteFileKind } from './document-store.js';
/** A connected document without its bytes: what a lookup by cloud identity needs. */
export interface SuiteCloudRecord {
    id: string;
    name: string;
    kind: SuiteFileKind;
    revision: number;
    cloud: Omit<SuiteCloudSource, 'baseline'>;
}
/**
 * A library entry without any bytes: what the file list, search, the embedded-document lookup and
 * the assistant's file picker need. `size` is the length of the document's bytes.
 */
export interface SuiteDocumentInfo {
    id: string;
    name: string;
    kind: SuiteFileKind;
    revision: number;
    modified: number;
    size: number;
    parent?: {
        id: string;
        path: string;
        revision: number;
    };
    sourceUrl?: string;
    cloud?: Omit<SuiteCloudSource, 'baseline'>;
}
export declare const DOCUMENTS = "documents";
export declare const INFO_STORE = "info";
export declare const RECOVERY_STORE = "recovery";
export declare function infoRecord(doc: SuiteDocument): SuiteDocumentInfo;
/**
 * Opens (and upgrades) the library database. An upgrade from an earlier version keeps every
 * document and fills the index from them in the same upgrade transaction, so a library is never
 * seen half migrated: the upgrade reads each document's bytes once, later loads never do.
 */
export declare function openDocumentDatabase(name: string): Promise<IDBDatabase>;
