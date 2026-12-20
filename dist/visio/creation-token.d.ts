declare const creationToken: unique symbol;
/** Opaque controller-owned intent; never retains document models or package bytes. */
export interface ViewerCreationToken {
    readonly [creationToken]: true;
}
export interface CreationContext {
    readonly sourceGeneration: number;
    readonly documentGeneration: number;
    readonly operationGeneration: number;
    readonly selectionIntent: number;
    readonly viewIntent: number;
    readonly pageId: string;
    readonly pageIndex: number;
}
export declare function creationCancelled(): DOMException;
export declare function sameCreationContext(left: CreationContext, right: CreationContext): boolean;
/** Weak ownership makes stale/foreign/forged tokens harmless without keeping abandoned drafts. */
export declare class ViewerCreationTokens {
    #private;
    private readonly context;
    constructor(context: () => CreationContext | undefined);
    capture(pageId: string): ViewerCreationToken;
    current(token: ViewerCreationToken): boolean;
    require(token: ViewerCreationToken): CreationContext;
}
export {};
