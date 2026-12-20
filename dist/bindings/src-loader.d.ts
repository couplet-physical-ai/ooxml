/** The file name in a URL's last path segment; the raw segment when it is not valid %-encoding. */
export declare function nameFromUrl(url: string): string | undefined;
export interface SrcLoader {
    /** Fetches `url` and loads it, superseding any fetch still in flight. */
    fetch(url: string, fileName: string | undefined): void;
    /** Drops the fetch in flight (new bytes or a model arrived, `src` was cleared, or destroy). */
    cancel(): void;
}
/**
 * Every failure in the chain (fetch throwing, HTTP errors, reading the body, naming) is reported
 * through `report`; a superseded fetch is aborted and neither loads nor reports. Without an explicit
 * file name the URL's last segment names the file.
 */
export declare function createSrcLoader(load: (bytes: Uint8Array, fileName: string | undefined) => Promise<void>, report: (error: unknown) => void): SrcLoader;
