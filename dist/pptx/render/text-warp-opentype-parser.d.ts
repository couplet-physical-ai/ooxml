import type { Font } from 'opentype.js';
export type OpenTypeFontParser = (buffer: ArrayBuffer) => Font;
type OpenTypeModuleShape = {
    parse?: OpenTypeFontParser;
    default?: {
        parse?: OpenTypeFontParser;
    };
};
/** True once {@link parseOpenTypeFont} can parse without an explicit module. */
export declare function isOpenTypeFontParserReady(): boolean;
/**
 * Load `opentype.js` on first demand and share that one import. It is only
 * needed to warp WordArt envelope glyphs along a font file's real outlines, so
 * it stays out of the initial bundle. A failed import is forgotten, so a later
 * demand retries it.
 */
export declare function preloadOpenTypeFontParser(): Promise<void>;
/**
 * Parse a font file with opentype.js as either its ESM namespace or its
 * CommonJS default object. Without an explicit `module`, the parser loaded by
 * {@link preloadOpenTypeFontParser} is used, and parsing before it is ready throws.
 */
export declare function parseOpenTypeFont(buffer: ArrayBuffer, module?: OpenTypeModuleShape | undefined): Font;
export {};
//# sourceMappingURL=text-warp-opentype-parser.d.ts.map