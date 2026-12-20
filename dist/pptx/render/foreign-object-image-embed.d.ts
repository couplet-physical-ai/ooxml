/**
 * Image self-containment for the SVG `foreignObject` raster export path.
 *
 * A `foreignObject` document is rasterised by drawing it into an `<img>`
 * loaded from a `blob:`/`data:` URL of the serialised SVG (see
 * `export/rasterize-foreign-object.ts`). Any image reference inside that SVG
 * that the browser cannot resolve on its own (a revoked/foreign `blob:` URL,
 * or a cross-origin `http(s):` URL without CORS headers) taints the canvas
 * once drawn, or fails to load at all. Most decks never hit this: embedded
 * media is already served as `data:` URLs by the load pipeline
 * (`mediaDataUrls`), so this module's job is mostly confirming that and
 * catching the exceptions (a `blob:` object URL for a just-exported preview,
 * or a user-supplied `http(s):` background image).
 *
 * `blob:` URLs are always same-origin re-fetchable (the tab that created
 * them can always read them back), so they are converted unconditionally.
 * `http(s):` URLs are attempted via a CORS fetch; a failure (network error,
 * missing `Access-Control-Allow-Origin`) is reported back as "unembeddable"
 * rather than silently left as a live URL, so the caller
 * (`rasterize-element.ts`) can fall back to the vector-SVG or html2canvas
 * path instead of shipping a raster with a hole in it.
 */
/** Result of attempting to make a clone's images self-contained. */
export interface ImageEmbedResult {
    /** `true` when every discovered image reference was inlined as a `data:` URI. */
    allEmbedded: boolean;
    /** Count of image references that could not be converted (network/CORS failure). */
    unembeddableCount: number;
}
/**
 * Fetch `url` and read it back as a `data:` URI. `mode: 'cors'` for any
 * non-`blob:` URL: a same-origin/CORS-permitting response is required for the
 * bytes to be readable at all, and this is also reused (see
 * `foreign-object-font-embed.ts`) to inline external font-stylesheet
 * resources (Google Fonts CSS2/gstatic.com both send permissive CORS
 * headers), where the same "readable or don't ship it" rule applies.
 */
export declare function fetchAsDataUrl(url: string): Promise<string | null>;
/**
 * Extract one `url(...)` reference without a regular expression. CSS values
 * can originate in a presentation, so a bounded linear scan avoids the
 * backtracking ambiguity that can make a permissive URL-matching pattern slow
 * on malformed input containing long whitespace runs.
 */
export declare function extractCssUrl(value: string): string | null;
/**
 * Walk `root` (a detached clone; safe to mutate) and inline every `<img src>`
 * and CSS `background-image: url(...)` that is not already a `data:` URI.
 * SVG `<image>` `href`/`xlink:href` references are handled too, since the
 * OOXML picture renderer may emit either.
 */
export declare function embedImagesOnClone(root: HTMLElement): Promise<ImageEmbedResult>;
//# sourceMappingURL=foreign-object-image-embed.d.ts.map