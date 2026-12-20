/**
 * Values a deck supplies (a font name, a colour) that the notes print document writes into its
 * `<style>` block. A font name is quoted so `;`, `}` and `url(` stay inside the string; a colour
 * must be a plain CSS colour. Anything else is dropped, never escaped into the rule.
 */
/**
 * A CSS font name: a plain name (letters, digits, spaces, hyphens) as it is, any other name in
 * quotes with nothing left in it that could leave the string.
 */
export declare function quotedFontName(name: string): string | undefined;
/** The colour when it is a hex, named, `rgb()` or `hsl()` colour; otherwise `undefined`. */
export declare function plainCssColor(value: string): string | undefined;
//# sourceMappingURL=notes-print-css.d.ts.map