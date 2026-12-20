import { type ParseVsdxOptions, type VisioDocument, type VisioPackageLimits } from 'ooxml-core/visio';
/** Check before reading a Blob or copying bytes for the worker. */
export declare function assertLoadSize(byteLength: number, limits?: Partial<VisioPackageLimits>): void;
export type CancellableParser = ((bytes: Uint8Array | ArrayBuffer, options?: Pick<ParseVsdxOptions, 'limits'>) => Promise<VisioDocument>) & {
    cancel?: () => void;
    /**
     * Reads only the pages `pageIds`: the document lists just those pages and leaves out what is
     * not per page (see `ParseVsdxOptions.pages`). Merge it with `mergeVisioPages`.
     */
    pages?: (bytes: Uint8Array | ArrayBuffer, pageIds: readonly string[]) => Promise<VisioDocument>;
    /** Releases the worker kept between page reads (and the styles, themes and masters it holds). */
    dispose?: () => void;
};
/** What a parse worker receives: the package, or the package and the pages to read. */
export type ParseWorkerRequest = ArrayBuffer | {
    bytes: ArrayBuffer;
    pages?: string[];
    limits?: Partial<VisioPackageLimits>;
};
export interface WorkerLike {
    onmessage: ((event: MessageEvent) => void) | null;
    onerror: ((event: ErrorEvent) => void) | null;
    postMessage(message: ParseWorkerRequest, transfer: Transferable[]): void;
    terminate(): void;
}
export type WorkerFactory = () => WorkerLike;
/**
 * One disposable worker per document prevents old parses and long CPU tasks from occupying the UI.
 * Reading some pages of the drawing already open is the exception: the worker that did it stays
 * for the next such read (the shared drawing changes often), so it reads the styles, themes and
 * masters once while their parts stay the same. A whole read, a failure, a timeout, a cancel or
 * `dispose` ends it.
 */
export declare function createWorkerParser(factory?: WorkerFactory, timeoutMs?: number): CancellableParser;
