/** Keep a load's resources private until the binding accepts its result. */
export declare function createPresentationLoadResources(handler: {
    dispose(): void;
}): {
    blobUrls: string[];
    /** The live viewer now owns the handler and media URLs. */
    commit(): void;
    /** Call in finally, after pending asset reads have settled. */
    releaseIfUncommitted(): void;
};
//# sourceMappingURL=presentation-load-resources.d.ts.map