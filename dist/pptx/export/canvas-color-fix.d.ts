/**
 * Modern-colour-space normalisation for html2canvas capture, shared by every
 * binding's export pipeline. Pure DOM helpers (no framework, no html2canvas
 * import) so each binding's thin `renderToCanvas` wrapper consumes one copy.
 *
 * html2canvas <= 1.x includes its own CSS parser that cannot handle newer
 * colour spaces (oklch/oklab/lch/lab/color()), causing "Attempting to parse an
 * unsupported color function" errors. Modern Chrome (111+) returns oklch/oklab
 * from `getComputedStyle()` rather than converting to rgb, so re-setting
 * computed values is not sufficient. Instead we convert every unsupported
 * colour value to sRGB via the Canvas 2D API (`ctx.fillStyle` always serialises
 * to `#rrggbb`/`rgba()`), then inline the result.
 *
 * The driver applies three passes over the cloned document:
 *   1. patch `<style>` elements (Tailwind v4 declares `--color-*` as oklch()),
 *   2. resolve `:root` / `<body>` inline custom properties,
 *   3. walk every element and convert computed colour values to sRGB.
 * It also converts `blob:` URLs to `data:` URLs so html2canvas can load them.
 */
/**
 * Extract a `blob:` URL from an arbitrary CSS value (e.g. the contents of a
 * `background-image: url("blob:...")` declaration).
 *
 * Implemented as a plain `indexOf` scan plus a single anchored regex match
 * rather than a single backtracking search across the whole string. A naive
 * `/url\(["']?(blob:[^"')]+)["']?\)/` pattern is retried by the regex engine
 * at every character offset; on a crafted string containing many repeated
 * `url(blob:` substrings with no closing quote/paren, each retry rescans to
 * the end of the string, giving quadratic (polynomial-ReDoS) behaviour. This
 * version locates `blob:` once (linear) and then matches only from that
 * fixed offset (`^` anchor, single attempt), so it stays linear regardless
 * of how many `blob:` occurrences the input contains.
 */
declare function extractBlobUrl(cssValue: string): string | null;
/**
 * Convert a single `blob:` URL to a `data:` URL via fetch + FileReader.
 * Returns `null` if the conversion fails (e.g. revoked blob).
 */
declare function blobUrlToDataUrl(blobUrl: string): Promise<string | null>;
/**
 * Find all `blob:` URLs in the cloned DOM and replace them with `data:` URLs.
 *
 * Why this is needed:
 * html2canvas-pro's OriginChecker parses blob URLs via an `<a>` element,
 * which reports `protocol = "blob:"` instead of the nested origin. This
 * makes blob URLs appear cross-origin, so `useCORS: true` causes
 * `crossOrigin = "anonymous"` to be set on the Image loader. Blob URLs
 * don't serve CORS headers, so the image load fails silently.
 *
 * Additionally, for `<img>` elements html2canvas reads
 * `img.currentSrc || img.src`. The cloned img may have already loaded
 * the blob URL before onclone fires, so `currentSrc` still returns the
 * old blob URL even after we update `src`. To defeat this, we replace the
 * element entirely so the new element has an empty `currentSrc`.
 */
export declare function convertBlobUrlsToDataUrls(root: HTMLElement): Promise<void>;
/**
 * Convert a single CSS colour value to an sRGB hex or `rgba()` string.
 * Returns the original value unchanged when the input is invalid or the
 * Canvas API is unavailable.
 */
declare function resolveColorToSrgb(value: string): string;
/**
 * Replace every unsupported colour-function call inside an arbitrary
 * CSS value string (gradients, box-shadow, stylesheet text, etc.).
 */
declare function replaceUnsupportedColors(value: string): string;
/**
 * Walks every element inside `root` and converts any computed colour
 * value that uses an unsupported colour function into sRGB, then
 * inlines the result so html2canvas only sees rgb()/hex.
 */
declare function resolveUnsupportedColours(root: HTMLElement): void;
/**
 * Tailwind v4 themes define colour tokens as oklch() on :root / <body>.
 * Resolve any inline custom properties whose values are unsupported
 * colour functions to sRGB equivalents.
 */
declare function resolveRootCustomProperties(doc: Document): void;
/**
 * Patch `<style>` elements in the cloned document, replacing oklch()
 * and other unsupported colour-function calls with sRGB equivalents.
 *
 * This catches CSS custom-property declarations on :root (e.g. from
 * Tailwind v4's `--color-*` tokens) that are defined in stylesheets
 * and thus not reachable via `element.style`.
 */
declare function patchStylesheets(doc: Document): void;
/**
 * Apply the full colour-normalisation pipeline to a cloned document, ready for
 * html2canvas to capture. Designed to run inside the `onclone` callback.
 *
 * 1. Convert blob: URLs to data: URLs (so html2canvas can load them).
 * 2. Patch `<style>` elements + resolve `:root`/`<body>` custom properties.
 * 3. Walk every element and convert computed colour values to sRGB.
 */
export declare function normalizeColorsForCapture(doc: Document, clonedEl: HTMLElement): Promise<void>;
/**
 * @internal Exported for unit testing only; not part of the public API.
 */
export declare const _testing: {
    readonly UNSUPPORTED_COLOR_RE: RegExp;
    readonly UNSUPPORTED_COLOR_FN_RE: RegExp;
    readonly resolveColorToSrgb: typeof resolveColorToSrgb;
    readonly replaceUnsupportedColors: typeof replaceUnsupportedColors;
    readonly resolveUnsupportedColours: typeof resolveUnsupportedColours;
    readonly resolveRootCustomProperties: typeof resolveRootCustomProperties;
    readonly patchStylesheets: typeof patchStylesheets;
    readonly convertBlobUrlsToDataUrls: typeof convertBlobUrlsToDataUrls;
    readonly blobUrlToDataUrl: typeof blobUrlToDataUrl;
    readonly extractBlobUrl: typeof extractBlobUrl;
    readonly COLOR_PROPERTIES: readonly string[];
    readonly COMPLEX_COLOR_PROPERTIES: readonly string[];
    /** Reset the lazily-cached scratch context (useful in tests). */
    readonly resetScratchCtx: () => void;
    /** Override the scratch context with a mock (useful in tests). */
    readonly setScratchCtx: (ctx: CanvasRenderingContext2D | null) => void;
};
export {};
//# sourceMappingURL=canvas-color-fix.d.ts.map