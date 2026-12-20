/**
 * The fonts a page already holds locally, as files a PDF can embed: every `@font-face` rule in
 * the document's `<style>` elements whose source is a `data:` or `blob:` URL (the deck's own
 * embedded fonts, which the viewers register that way). Remote sources are skipped, so reading
 * them never makes a network request. Whether a font may be embedded is decided later by
 * `PdfFontSet` from the font's own licence flags.
 */
import type { PdfFontFile } from 'ooxml-core/pdf/write';
/** The subset of `Document` this needs, so tests can pass a fake. */
export interface FontFaceSourceDocument {
    querySelectorAll(selector: 'style'): ArrayLike<{
        textContent: string | null;
    }>;
}
/** One `@font-face` rule with a local source. */
export interface LocalFontFace {
    family: string;
    bold: boolean;
    italic: boolean;
    url: string;
}
/** Parse the `@font-face` rules of `css` that name a `data:` or `blob:` source. */
export declare function parseLocalFontFaces(css: string): LocalFontFace[];
/** The bytes of a `data:` or `blob:` font URL (both local to the page), or `undefined`. */
export declare function readLocalFontBytes(url: string): Promise<Uint8Array | undefined>;
/** The local font files of `doc`'s `@font-face` rules (see the module comment). */
export declare function collectLocalFontFiles(doc: FontFaceSourceDocument): Promise<PdfFontFile[]>;
