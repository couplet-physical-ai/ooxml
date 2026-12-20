import { type DocumentRecoveryStore } from 'ooxml-core/embedding';
import { type SuiteCloudRecord, type SuiteDocumentInfo } from './document-store-db.js';
export type SuiteFileKind = 'docx' | 'xlsx' | 'pptx' | 'vsdx';
/** Host-serialized safe identity/revision fields for a connected provider. */
export interface SuiteCloudFile {
    [key: string]: unknown;
    name: string;
    kind: SuiteFileKind;
    access: 'read' | 'write' | 'unknown';
    driveId?: string;
    itemId?: string;
    parentId?: string;
    eTag?: string;
}
/** Stable identifiers only. Capability links and authentication tokens must never be persisted. */
export interface SuiteCloudSource {
    /** Missing on legacy records, which belong to OneDrive. Use a stable provider/account namespace. */
    providerId?: string;
    providerLabel?: string;
    file: SuiteCloudFile;
    baseline: Uint8Array;
    pending: boolean;
}
export interface SuiteDocument {
    id: string;
    name: string;
    kind: SuiteFileKind;
    bytes: Uint8Array;
    revision: number;
    modified: number;
    parent?: {
        id: string;
        path: string;
        revision: number;
    };
    sourceUrl?: string;
    cloud?: SuiteCloudSource;
}
export declare function suiteFileKind(name: string): SuiteFileKind;
export type { SuiteCloudRecord, SuiteDocumentInfo } from './document-store-db.js';
/** Browser persistence with transactional revision checks, shared by tabs and Teams attachments. */
export declare class SuiteDocumentStore {
    private readonly db;
    constructor(name?: string);
    /**
     * Every document with its bytes. Prefer `listInfo()`, which reads no bytes, and `get(id)` for
     * the one document that is opened.
     */
    list(): Promise<SuiteDocument[]>;
    /** The library without reading any document bytes (see `SuiteDocumentInfo`). */
    listInfo(): Promise<SuiteDocumentInfo[]>;
    /** Connected documents without reading any document bytes (see `SuiteCloudRecord`). */
    listCloud(): Promise<SuiteCloudRecord[]>;
    get(id: string): Promise<SuiteDocument>;
    /** Bind recovery to a library file and its current saved revision, independent of its name. */
    recovery(id: string, revision: () => number): DocumentRecoveryStore;
    create(name: string, bytes: Uint8Array, extra?: Pick<SuiteDocument, 'parent' | 'sourceUrl' | 'cloud'>): Promise<SuiteDocument>;
    /** Remove one library copy and cached embedded children atomically. Returns snapshots for Undo. */
    remove(id: string, expected: number): Promise<SuiteDocument[]>;
    /** All replacements succeed together, including child and parent when saving an embedding. */
    commit(changes: {
        document: SuiteDocument;
        expected: number;
    }[]): Promise<void>;
}
