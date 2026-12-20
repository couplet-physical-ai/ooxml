import type { RecoveryOffer } from '../files/recover-dialog.js';
export type { RecoveryOffer } from '../files/recover-dialog.js';
import { type RecoveryEntry, type RecoveryStore } from '../files/recovery-store.js';
import type { ViewerController } from './controller.js';
export { storageRecoveryStore, type RecoveryStore } from '../files/recovery-store.js';
export declare function indexedDbRecoveryStore(factory?: IDBFactory): RecoveryStore | undefined;
/** A store in memory, for tests and for hosts without browser storage. */
export declare function memoryRecoveryStore(): RecoveryStore & {
    entries: Map<string, RecoveryEntry>;
};
interface Timers {
    setInterval(handler: () => void, ms: number): unknown;
    clearInterval(id: unknown): void;
}
/**
 * File > Options > Save > AutoRecover. While it is on, a drawing with unsaved changes is copied to
 * the store every few minutes and when the page is hidden. Opening a file whose name has a kept
 * copy offers it back, and saving a copy (File > Save) removes it, since the copy then exists as a
 * file. A kept copy is offered even after the option is switched off: the data is already there.
 */
export declare class ViewerAutoRecover {
    #private;
    private readonly controller;
    private readonly fileName;
    private readonly offer;
    private readonly now;
    private readonly restore;
    private readonly project?;
    constructor(controller: ViewerController, fileName: () => string, 
    /** The store, or a getter read at each use so a host can swap it (the `storage` property). */
    store: RecoveryStore | undefined | (() => RecoveryStore | undefined), offer: (offer: RecoveryOffer) => void, now?: () => number, timers?: Timers, restore?: (bytes: Uint8Array, requiresCopy: boolean) => Promise<void>, project?: {
        dirty(): boolean;
        requiresCopy?(): boolean;
        snapshot(bytes: Uint8Array): Promise<Uint8Array>;
    } | undefined);
    private get store();
    /** Apply the option: copy every `minutes` minutes while `enabled`. */
    configure(enabled: boolean, minutes: number): void;
    get enabled(): boolean;
    /** Copy the drawing now if it has unsaved changes; true when a copy was kept. */
    saveNow(): Promise<boolean>;
    /** A copy of the drawing was saved as a file: the kept one is no longer needed. */
    saved(): void;
    /**
     * A file has finished opening and has its name: look for a kept copy of it. Called by the viewer
     * once the name is known (the controller reports the document before that).
     */
    opened(): void;
    /** Also copy when the page is hidden, the last moment a closing tab reliably gets. */
    wire(doc: Document): () => void;
    dispose(): void;
}
