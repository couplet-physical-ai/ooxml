export declare const RENDER_CACHE_MAX_BYTES: number;
/** FIFO retention limit; oversized results still render, but are not memoised. */
export declare function setBoundedRenderCache<T>(cache: Map<string, T>, key: string, value: T, maxEntries: number): void;
