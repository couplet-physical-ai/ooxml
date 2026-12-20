/** `fetch`-shaped dependency, injected so this stays testable without a real network. */
export type FetchLike = (url: string) => Promise<{
    ok: boolean;
    text: () => Promise<string>;
    arrayBuffer: () => Promise<ArrayBuffer>;
}>;
/**
 * Fetch the outline-ready bytes for `referencedFamily` (the family as
 * referenced in the deck, e.g. "Calibri") at `cssHref` (the same href
 * `resolveGoogleWebfontHref` built), resolving through the same
 * canonical/stand-in lookup `matchGoogleWebfontFragments` used to decide
 * what the stylesheet actually serves.
 *
 * Returns `undefined` on any failure; never throws.
 */
export declare function fetchGoogleWebfontOutlineBytes(cssHref: string, referencedFamily: string, bold: boolean, italic: boolean, fetchImpl: FetchLike): Promise<Uint8Array | undefined>;
//# sourceMappingURL=text-warp-outline-webfont-fetch.d.ts.map