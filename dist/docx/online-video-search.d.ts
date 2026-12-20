/** One video a search found: its player or watch address, which the allow-list must accept. */
export interface OnlineVideoSearchResult {
    title: string;
    /** An https embed or watch address; results whose host `onlineVideoHosts` lacks are not offered. */
    url: string;
    /** An https picture of the video, loaded by the browser from the address the provider gives. */
    thumbnailUrl?: string;
    /** Who published the video, shown under its title. */
    publisher?: string;
    durationSeconds?: number;
}
/**
 * A host's video search for Insert > Online Video (bring your own; none by default). The editor
 * sends only the words the user types in the search box, when they press Search.
 */
export interface OnlineVideoSearchProvider {
    /** The service named beside the search box ("Search YouTube"). */
    readonly name: string;
    search(query: string, options: {
        signal: AbortSignal;
        locale: string;
    }): Promise<readonly OnlineVideoSearchResult[]>;
}
/** The longest query the editor sends and the most results it lists. */
export declare const MAX_VIDEO_QUERY_LENGTH = 200;
export declare const MAX_VIDEO_RESULTS = 25;
/** The results a user may insert: an https address on an allowed host, capped and de-duplicated. */
export declare function allowedVideoResults(results: readonly OnlineVideoSearchResult[], hosts: readonly string[]): OnlineVideoSearchResult[];
/** `m:ss` or `h:mm:ss`. */
export declare function formatVideoDuration(seconds: number): string;
