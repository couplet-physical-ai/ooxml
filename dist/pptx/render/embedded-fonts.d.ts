/**
 * embedded-fonts.ts: Pure (no DOM-injection) helpers for the embedded-font
 * subsystem, shared across the React, Vue, and Angular bindings.
 *
 * All DOM side effects (injecting the managed `<style>` element, minting /
 * revoking object URLs) stay in each binding; everything here is pure. The
 * managed `<style>` element id is binding-specific and stays in each binding.
 *
 * The core load pipeline (`PptxHandlerRuntimeEmbeddedFonts`) de-obfuscates
 * the OOXML XOR layer (or decompresses an EOT part) and produces a
 * ready-to-use `dataUrl` for each style variant, on the first read of that
 * variant's data, so one {@link PptxEmbeddedFont} corresponds to a single
 * style variant (regular / bold / italic / boldItalic), distinguished by its
 * `bold` and `italic` flags. As a defence-in-depth fallback, an entry without a
 * usable `dataUrl` but carrying obfuscated `originalPartBytes` + `fontGuid`
 * (or clear-text `rawFontData`) is de-obfuscated here and minted into a `Blob`
 * object URL by the binding.
 */
import type { PptxEmbeddedFont } from 'ooxml-core/pptx';
import type { FontUrlSource } from '../../fonts/host-fonts.js';
export { isInjectableUrl, resolveEmbeddedFontClearBytes } from './embedded-font-bytes.js';
export { readFontFileStyle, selectTrustedEmbeddedFonts } from './embedded-font-trust.js';
export type { FontFileStyle } from './embedded-font-trust.js';
/** Map a resolved CSS font format to the MIME type for a minted `Blob`. */
export declare function fontMimeForFormat(format: string): string;
/**
 * Normalise an entry's declared format to one of the allowed `format()` hints,
 * falling back to `truetype`.
 */
export declare function normalizeFontFormat(format: string | undefined): string;
/** A single resolved variant ready to be emitted as a `@font-face` rule. */
export interface ResolvedFontVariant {
    name: string;
    url: string;
    format: string;
    weight: string;
    style: string;
    /** Object URL minted for this variant (must be revoked on cleanup). */
    objectUrl?: string;
}
/**
 * A font file the host serves by URL, the original form of the `fonts` option, which now also
 * takes font bytes and `FontFace` objects (`HostFont`, `fonts/host-fonts.ts`).
 */
export type ViewerFontSource = FontUrlSource;
/**
 * Factory the (impure) object-URL minting is delegated to, so the resolution
 * logic stays pure and testable. The binding supplies a real implementation
 * backed by `Blob` + `URL.createObjectURL`; tests can stub it. Returning
 * `null` signals object URLs are unsupported in the current runtime.
 */
export type ObjectUrlFactory = (bytes: Uint8Array, mime: string) => string | null;
/**
 * Resolve a single embedded-font entry to an injectable variant.
 *
 * Prefers the de-obfuscated `dataUrl` produced by the core loader. Falls back
 * to de-obfuscating `originalPartBytes` with `fontGuid` (or using clear-text
 * `rawFontData` directly) and minting an object URL via `mintObjectUrl` when no
 * usable data URL is present. Returns `null` when the entry cannot be safely
 * rendered.
 *
 * Pure aside from the injected `mintObjectUrl` callback (which the binding owns).
 */
export declare function resolveFontVariant(font: PptxEmbeddedFont, mintObjectUrl: ObjectUrlFactory): ResolvedFontVariant | null;
/** Build the `@font-face` rule text for one resolved variant. */
export declare function buildFontFaceRule(variant: ResolvedFontVariant): string;
/**
 * Build a safe `@font-face` stylesheet for host-provided font sources.
 *
 * @deprecated The bindings no longer inject this stylesheet: the `fonts` option registers
 * `FontFace` objects through `createPptxHostFonts` (`host-fonts-controller.ts`), which also takes
 * font bytes. Kept for hosts that build their own `<style>`.
 */
export declare function buildUserFontFaceStyles(fonts: readonly ViewerFontSource[] | undefined): string;
/** The product of resolving an embedded-font list: CSS, families, live URLs. */
export interface EmbeddedFontStyles {
    /** The generated `@font-face` stylesheet text. */
    fontFaceCss: string;
    /**
     * Distinct CSS `font-family` strings for the embedded families, each with
     * substitution fallbacks resolved (e.g. `'"Calibri", "Carlito", …'`).
     */
    fontFamilies: string[];
    /** Object URLs minted while resolving (the caller must revoke these). */
    objectUrls: string[];
}
/**
 * Resolve a list of embedded fonts into the injectable `@font-face` stylesheet,
 * the distinct substitution-resolved family strings, and any object URLs minted
 * along the way (so the caller can track them for revocation).
 *
 * The stylesheet only registers typefaces whose files match them (see
 * {@link selectTrustedEmbeddedFonts}); a rejected one is left to the Google
 * Fonts stylesheet, which `resolveGoogleWebfontHref` then requests for it.
 * `fontFamilies` still lists every embedded family, since the deck embeds it.
 *
 * Pure aside from the injected `mintObjectUrl` callback.
 */
export declare function buildEmbeddedFontStyles(fonts: readonly PptxEmbeddedFont[] | null | undefined, mintObjectUrl: ObjectUrlFactory): EmbeddedFontStyles;
//# sourceMappingURL=embedded-fonts.d.ts.map