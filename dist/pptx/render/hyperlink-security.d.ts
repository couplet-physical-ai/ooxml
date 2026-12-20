/**
 * Lets deck links without a scheme (`notes.html`, `/docs/`, `#part`) open, resolved against the
 * host page's address. Off by default; it applies to every viewer on the page.
 */
export declare function setOpenRelativeHyperlinks(enabled: boolean): void;
/** Authoring policy: stored references may include relative and file paths; browser navigation is narrower. */
export declare function isUrlSafe(url: string | undefined): boolean;
/**
 * Open an external link in a new tab, isolated from this page (`noopener`, `noreferrer`). A deck's
 * own frame target (`@tgtFrame`) is kept for round trip only: it never decides where a link opens,
 * so a deck cannot navigate the app or its host away.
 */
export declare function safeOpenUrl(url: string): boolean;
/**
 * Clamp a slide index to the valid range `[0, totalSlides - 1]`.
 *
 * Returns `null` if `totalSlides` is 0 or negative.
 */
export declare function clampSlideIndex(index: number, totalSlides: number): number | null;
/**
 * Resolve an `ElementActionType` to a concrete slide index.
 *
 * @param actionType - The high-level action type
 * @param currentSlideIndex - Current slide (for next/prev)
 * @param totalSlides - Total number of slides
 * @param targetSlideIndex - Explicit target index (for "slide" type)
 * @returns The resolved slide index, `"endShow"` for ending the presentation,
 *          or `null` if no navigation is needed.
 */
export declare function resolveSlideJump(actionType: string, currentSlideIndex: number, totalSlides: number, targetSlideIndex?: number): number | 'endShow' | null;
/**
 * Check whether a URL string is a PowerPoint internal action URL
 * (`ppaction://hlinksldjump`, `ppaction://hlinkshowjump`, etc.).
 */
export declare function isPpactionUrl(url: string | undefined): boolean;
/**
 * Resolve a raw hyperlink value to a renderable, safe `href`, or `undefined`
 * when it should not be a plain link (empty, unsafe, or an internal
 * `ppaction://` slide jump).
 */
export declare function resolveHyperlinkHref(url: string | undefined): string | undefined;
/**
 * Parsed result from a `ppaction://` URL passed through text-level
 * hyperlink click handlers. The URL may have an encoded `slideIndex`
 * query parameter for internal slide jump targets.
 */
export interface ParsedPpaction {
    /** The original action string (e.g. `ppaction://hlinksldjump`). */
    action: string;
    /** Zero-based target slide index (from encoded query parameter). */
    targetSlideIndex?: number;
}
/**
 * Parse a `ppaction://` URL string that may contain an encoded
 * `slideIndex` query parameter.
 *
 * Text-level hyperlinks encode slide jump targets as
 * `ppaction://hlinksldjump?slideIndex=<n>` so the target index can
 * travel through the `onHyperlinkClick(url)` callback without
 * changing its signature.
 *
 * The `action` field in the result contains the original action URL
 * with only the synthetic `slideIndex` parameter removed (preserving
 * any other query parameters like `?jump=nextslide` for hlinkshowjump).
 *
 * Returns `null` if the URL is not a `ppaction://` URL.
 */
export declare function parsePpactionUrl(url: string): ParsedPpaction | null;
//# sourceMappingURL=hyperlink-security.d.ts.map