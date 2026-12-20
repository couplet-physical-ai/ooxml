import type { OnlineVideoSearchProvider } from './online-video-search.js';
export interface YouTubeVideoSearchOptions {
    /** The host's YouTube Data API key (the host's quota and terms; never bundled). */
    apiKey: string;
    /** Embed through `www.youtube-nocookie.com` (the default) or `www.youtube.com`. */
    privacyEnhanced?: boolean;
    /** Restrict results (`strict`, `moderate`, `none`); default `moderate`. */
    safeSearch?: 'strict' | 'moderate' | 'none';
    fetch?: typeof fetch;
}
/**
 * An adapter for the documented YouTube Data API v3 `search.list` endpoint. Not used unless the
 * host creates it and assigns it to `onlineVideoSearch`; add the embed host it returns
 * (`www.youtube-nocookie.com` or `www.youtube.com`) to `onlineVideoHosts`.
 */
export declare function createYouTubeVideoSearch(options: YouTubeVideoSearchOptions): OnlineVideoSearchProvider;
