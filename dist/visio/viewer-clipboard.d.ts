import type { ViewerController, ViewerState } from './controller.js';
export type ClipboardOperation = 'copy' | 'cut' | 'paste';
/** Browser clipboard transport only; payload and source transactions belong to core/controller. */
export declare class ViewerClipboard {
    #private;
    private readonly root;
    private readonly controller;
    private readonly announce;
    private readonly refresh;
    /** True when a host capability refuses the operation (`capabilities.copy`). */
    private readonly blocked;
    constructor(root: ShadowRoot, controller: ViewerController, announce: (message: string) => void, refresh: () => void, 
    /** True when a host capability refuses the operation (`capabilities.copy`). */
    blocked?: (operation: ClipboardOperation) => boolean);
    private get clipboard();
    /** When asynchronous APIs are absent, the browser's native clipboard event keeps its data. */
    canUseAsync(operation: ClipboardOperation): boolean;
    private baseReason;
    private selectionReason;
    private hasPromiseWrite;
    /** Why the operation is unavailable now, or an empty string when it can run. */
    reason(operation: ClipboardOperation, state: ViewerState): string;
    private operationReason;
    run(operation: ClipboardOperation, event?: ClipboardEvent): Promise<void>;
    /**
     * Listen for the browser's clipboard events. By default they become ribbon actions; a surface
     * without a ribbon passes its own `dispatch`.
     */
    wire(dispatch?: (operation: ClipboardOperation, event: ClipboardEvent) => void): () => void;
    render(state: ViewerState): void;
}
