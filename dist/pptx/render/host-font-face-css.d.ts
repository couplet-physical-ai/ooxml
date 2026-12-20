/**
 * The fonts a viewer has as `@font-face` rules, for documents that cannot see the page's fonts.
 *
 * Host fonts (the `fonts` option) are registered as `FontFace` objects, which only the page
 * itself uses, and a deck's embedded fonts are `@font-face` rules in the page's own `<style>`
 * (`embedded-fonts-sheet.ts`). A slide drawn into an SVG image (the `foreignObject` raster
 * export, `foreign-object-font-embed.ts`) or printed from another document (`svg-print.ts`)
 * carries its fonts as CSS, so each viewer registers a source of rules here: its host fonts with
 * {@link registerHostFontFaceCss}, its deck's embedded fonts with
 * {@link registerEmbeddedFontFaceCss}. The raster export already copies the page's `<style>`
 * rules and adds {@link collectHostFontFaceCss}; vector print adds both kinds,
 * `collectPrintFontFaceCss` (`print-font-face-css.ts`).
 *
 * @module render/host-font-face-css
 */
type Source = () => readonly string[];
/** Add a source of host font rules (one `@font-face` block per entry). Returns its removal. */
export declare function registerHostFontFaceCss(source: Source): () => void;
/** Add a source of a deck's embedded font rules. Returns its removal. */
export declare function registerEmbeddedFontFaceCss(source: Source): () => void;
/**
 * Every registered host font as `@font-face` CSS, without repeated rules, or `''`. A rule that
 * contains `<` is dropped, so the text can never close the `<style>` it is placed in.
 */
export declare function collectHostFontFaceCss(): string;
/**
 * The embedded fonts of the open decks, then the host fonts (which win for the same face, as
 * they do on the page), after the rules of `first`, without repeated rules, or `''`.
 * `collectPrintFontFaceCss` (`print-font-face-css.ts`) puts the symbol face first.
 */
export declare function collectDeckAndHostFontFaceCss(first?: readonly string[]): string;
export {};
//# sourceMappingURL=host-font-face-css.d.ts.map