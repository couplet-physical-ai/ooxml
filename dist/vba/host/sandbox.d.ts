/**
 * Starts a macro Worker inside a sandboxed frame and returns the channel `VbaRunner` drives
 * (`ooxml-core/vba/run`). The frame is hidden, has an opaque origin and a policy that refuses
 * every network request; the Worker it makes runs `ooxml-core/vba/worker`. The page talks to the
 * Worker over a MessagePort it created, so nothing else in the frame can speak for it. Stopping
 * the channel removes the frame, which ends the Worker at once, whatever it is doing.
 */
import type { VbaWorkerChannel } from 'ooxml-core/vba/run';
export interface VbaSandboxOptions {
    /**
     * The Worker script (`VBA_WORKER_SOURCE` of `ooxml-core/vba/worker-source`), or a function that
     * loads it. By default that entry is imported on first use.
     */
    readonly workerSource?: string | (() => string | Promise<string>);
    /** Where the hidden frame goes (the document's body by default). */
    readonly container?: HTMLElement;
    /** How long the frame may take to load, in milliseconds (10 s). */
    readonly loadTimeoutMillis?: number;
}
/** Makes the sandbox frame and its Worker; the Worker announces itself on the channel. */
export declare function createVbaSandboxChannel(options?: VbaSandboxOptions): Promise<VbaWorkerChannel>;
