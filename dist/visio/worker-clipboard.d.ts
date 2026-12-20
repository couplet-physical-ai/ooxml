export interface ClipboardCaptureRequest {
    bytes: ArrayBuffer;
    pageId: string;
    shapeIds: readonly string[];
}
export interface ClipboardWorkerLike {
    onmessage: ((event: MessageEvent) => void) | null;
    onerror: ((event: ErrorEvent) => void) | null;
    postMessage(message: ClipboardCaptureRequest, transfer: Transferable[]): void;
    terminate(): void;
}
export type CancellableClipboardCapture = ((bytes: Uint8Array, pageId: string, shapeIds: readonly string[]) => Promise<string>) & {
    cancel?: () => void;
};
/** Isolated source capture with an owned input, bounded response and cancellable lifetime. */
export declare function createWorkerClipboardCapture(factory?: () => ClipboardWorkerLike, timeoutMs?: number): CancellableClipboardCapture;
