import type { PptxEmbeddedFont, PptxSlide } from 'ooxml-core/pptx';
import type { FetchLike } from './text-warp-outline-webfont-fetch.js';
/** What {@link loadDeckWebfontOutlines} needs from a `GlyphOutlineFontCache`. */
export interface WebfontOutlineRegistrar {
    registerFontBytes(family: string, bold: boolean, italic: boolean, bytes: Uint8Array): boolean;
}
/** Families used by glyph-envelope WordArt anywhere in `slides`. */
export declare function collectGlyphEnvelopeFontFamilies(slides: readonly PptxSlide[]): Set<string>;
export interface LoadDeckWebfontOutlinesOptions {
    slides: readonly PptxSlide[];
    embeddedFonts: readonly PptxEmbeddedFont[];
    /** From `resolveGoogleFontsCss2Base`; `null` disables the fallback. */
    googleFontsBase: string | null;
    cache: WebfontOutlineRegistrar;
    /** Checked between fetches; a superseded deck stops registering. */
    isCancelled?: () => boolean;
    fetchImpl?: FetchLike;
}
/**
 * Fetch and register the outline bytes of the webfonts glyph-envelope
 * WordArt uses. Resolves `true` when any font was registered (the binding
 * then repaints), `false` otherwise. Best-effort; never rejects.
 */
export declare function loadDeckWebfontOutlines(options: LoadDeckWebfontOutlinesOptions): Promise<boolean>;
//# sourceMappingURL=deck-webfont-outlines.d.ts.map