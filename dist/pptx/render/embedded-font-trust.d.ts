/**
 * embedded-font-trust.ts: decide whether a deck's embedded font files really
 * are the faces they are registered as.
 *
 * An embedded font is registered under the deck's typeface name, with its
 * weight and style taken from the slot it sits in (regular / bold / italic /
 * boldItalic). Nothing in the package guarantees the file matches the slot:
 * authoring tools have been seen to write one family's files into every
 * weight-named typeface ("DM Sans Light", "DM Sans Medium", ... all pointing at
 * the same SemiBold file). Registered blindly, every Light run renders
 * SemiBold.
 *
 * The check compares each file's own OS/2 `usWeightClass` and italic flags
 * with what its slot and typeface name imply (see `resolveFontWeight`). It
 * only judges typefaces that Google Fonts serves, the one case where a
 * correct replacement is available: a rejected typeface is requested from the
 * catalogue instead. A brand font with no other source keeps its embedded
 * files whatever they contain, since a wrong weight of the right typeface
 * still beats a generic fallback.
 *
 * A typeface is accepted or rejected as a whole. Keeping some of its faces
 * would be worse than keeping none: CSS matches weights within the first
 * family that has any face, so a lone bold face would paint the regular text
 * bold.
 *
 * @module render/embedded-font-trust
 */
import type { PptxEmbeddedFont } from 'ooxml-core/pptx';
/** Weight and style a font file declares about itself. */
export interface FontFileStyle {
    /** OS/2 `usWeightClass`, normalised to the CSS 1-1000 scale. */
    weight: number;
    /** OS/2 `fsSelection` ITALIC/OBLIQUE or `head.macStyle` italic. */
    italic: boolean;
}
/**
 * Read the weight and italic flags from an uncompressed sfnt (TTF/OTF) font,
 * or `undefined` when the bytes are not one or lack an OS/2 table. WOFF/WOFF2
 * files compress their tables and are left unjudged.
 */
export declare function readFontFileStyle(bytes: Uint8Array): FontFileStyle | undefined;
/**
 * Whether the embedded files of `typeface` in `fonts` may be registered (see
 * the module comment). Reads only that typeface's files, so a caller that
 * needs one family does not decode the others; the answer is the same as
 * membership in {@link selectTrustedEmbeddedFonts}.
 */
export declare function isEmbeddedTypefaceTrusted(fonts: readonly PptxEmbeddedFont[], typeface: string): boolean;
/**
 * The embedded fonts that may be registered as `@font-face` rules, and that
 * count as covering their family when deciding what to request from Google
 * Fonts. See the module comment for the rule.
 */
export declare function selectTrustedEmbeddedFonts(fonts: readonly PptxEmbeddedFont[] | null | undefined): PptxEmbeddedFont[];
//# sourceMappingURL=embedded-font-trust.d.ts.map