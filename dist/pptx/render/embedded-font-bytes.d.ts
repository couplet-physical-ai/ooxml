/**
 * embedded-font-bytes.ts: validate an embedded font's URL and recover its
 * clear-text bytes. Split out of `embedded-fonts.ts` so the trust check in
 * `embedded-font-trust.ts` can read font files without a circular import.
 *
 * @module render/embedded-font-bytes
 */
import type { PptxEmbeddedFont } from 'ooxml-core/pptx';
/**
 * True when `url` is safe to interpolate into `src: url("…")`.
 *
 * Accepts `blob:` URLs (minted by the binding from de-obfuscated bytes) and
 * base64 `data:font/…` URLs produced by the core loader; everything else is
 * rejected to prevent CSS-injection / exfiltration via a hostile PPTX.
 */
export declare function isInjectableUrl(url: string): boolean;
/**
 * Resolve an embedded-font entry to its raw (clear-text) font bytes,
 * independent of how the caller will use them (CSS `@font-face` injection via
 * {@link resolveFontVariant}, or glyph-outline parsing via
 * `text-warp-outline-font-cache.ts`). Tries, in order: decoding the core
 * loader's own `dataUrl` (the common case), the preserved `rawFontData`, and
 * de-obfuscating `originalPartBytes` with `fontGuid`. Returns `undefined` when
 * none of these yield usable bytes.
 */
export declare function resolveEmbeddedFontClearBytes(font: PptxEmbeddedFont): Uint8Array | undefined;
//# sourceMappingURL=embedded-font-bytes.d.ts.map