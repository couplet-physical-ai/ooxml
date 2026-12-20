import type { PictureWorkerRequest, PictureWorkerResult } from './picture-worker-protocol.js';
/** Only local URLs minted for file content are accepted. */
export declare function localPictureBlob(url: string, signal: AbortSignal): Promise<Blob>;
export declare function pictureDataUrl(blob: Blob): Promise<string>;
export declare function createPictureWorker(signal: AbortSignal): {
    send: (request: PictureWorkerRequest) => Promise<PictureWorkerResult>;
    open(blob: Blob): Promise<{
        kind: 'opened';
        width: number;
        height: number;
        source: Blob;
    }>;
    close: () => void;
    /** Closed by `close()`, or by a timeout, abort or worker error, after which `send` rejects. */
    readonly closed: boolean;
};
//# sourceMappingURL=picture-worker-client.d.ts.map