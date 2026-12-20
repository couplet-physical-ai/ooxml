/**
 * The in-page fallback for copied slide packages.
 *
 * Safari and iPadOS do not accept custom `web ` clipboard formats, so a copied slide package cannot
 * travel through the system clipboard there. The package is kept here instead, at module level, so
 * every viewer in the same document (one deck to another) can still paste it. Only the latest copy
 * is kept, and nothing leaves the page.
 */
/** A slide package held in the page, with the text preview written beside it. */
export interface InPageSlidePackage {
    /** The serialized package (`serializeSlidePackageClipboard` output). */
    readonly text: string;
    /** The plain-text preview offered to other applications. */
    readonly preview: string;
}
/** Keep `value` as the page's copied slide package, replacing the previous one. */
export declare function storeInPageSlidePackage(value: InPageSlidePackage): void;
/** The slide package last copied in this page, or `null`. */
export declare function readInPageSlidePackage(): InPageSlidePackage | null;
/** Forget the page's copied slide package (a failed copy, or tests). */
export declare function clearInPageSlidePackage(): void;
//# sourceMappingURL=slide-package-page-store.d.ts.map