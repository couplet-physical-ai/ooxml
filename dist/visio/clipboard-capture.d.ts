import { type CancellableClipboardCapture } from './worker-clipboard.js';
export interface ViewerClipboardState {
    readonly ready: boolean;
    readonly preparing: boolean;
    readonly error: Error | null;
}
export declare const EMPTY_CLIPBOARD_STATE: ViewerClipboardState;
declare const tokenBrand: unique symbol;
export interface ViewerClipboardToken {
    readonly [tokenBrand]: true;
}
/** Scalar identity only: pending host tokens retain no document model or source bytes. */
export interface ClipboardContext {
    readonly sourceGeneration: number;
    readonly documentGeneration: number;
    readonly operationGeneration: number;
    readonly selectionIntent: number;
    readonly pageId: string;
    readonly selectionCount: number;
    readonly shapeIds: readonly string[];
}
/** One prepared capture shared by gestures and native clipboard events. No Office format logic. */
export declare class ViewerClipboardCapture {
    #private;
    private readonly context;
    private readonly bytes;
    private readonly changed;
    private readonly capture;
    constructor(context: () => ClipboardContext | undefined, bytes: () => Uint8Array, changed: (state: ViewerClipboardState) => void, capture?: CancellableClipboardCapture);
    token(): ViewerClipboardToken;
    require(token: ViewerClipboardToken): ClipboardContext;
    prepared(token: ViewerClipboardToken): string | null;
    prepare(token: ViewerClipboardToken): Promise<string>;
    refresh(): void;
    destroy(): void;
    /** Called while the controller commits an invalidating state, without nested notification. */
    reset(): void;
}
export {};
