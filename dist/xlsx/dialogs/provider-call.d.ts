export declare const PROVIDER_TIMEOUT_MS = 60000;
export declare function callProvider<T>(run: (signal: AbortSignal) => Promise<T>, timeoutMs?: number): Promise<T>;
