/**
 * What a host font entry is and when two are the same face: the types of the `fonts` option and
 * the light checks `host-fonts.ts` and the framework bindings share (`sameHostFonts` decides
 * whether a binding forwards the option), kept apart so an entry point that only compares or
 * re-exports them does not carry the registration code.
 *
 * @module fonts/host-font-keys
 */
import type { PdfFontFile } from 'ooxml-core/pdf/write';
/** A font file the host serves itself: a `blob:`, base64 `data:` or `http(s):` URL. */
export interface FontUrlSource {
    family: string;
    src: string;
    format?: 'truetype' | 'opentype' | 'woff' | 'woff2';
    weight?: string | number;
    style?: 'normal' | 'italic';
}
/** One font the host supplies (see the module comment). */
export type HostFont = PdfFontFile | FontUrlSource | FontFace;
/** The `fonts` option every product takes; `null` or omitted registers nothing. */
export type HostFontsOption = readonly HostFont[] | null | undefined;
/** Whether `value` is a `FontFace` (by shape, so tests and other realms qualify). */
export declare function isFontFace(value: unknown): value is FontFace;
/** Whether `src` is a URL the helper may hand to `FontFace` (see {@link FontUrlSource}). */
export declare function isFontSourceUrl(src: string): boolean;
/** Whether `font` is a byte entry (`{ family, data }`). */
export declare const isHostFontBytes: (font: HostFont) => font is PdfFontFile;
export declare const isUrl: (font: HostFont) => font is FontUrlSource;
export declare const weightOf: (font: FontUrlSource) => string;
/** An entry's identity: equal keys are the same face. `null` for an entry that is not usable. */
export declare function keyOf(font: HostFont): string | null;
/**
 * Whether two `fonts` values register the same faces: a framework binding forwards the option
 * only when this is false, so a re-render that builds a new array of the same entries (the same
 * bytes, URL or `FontFace`) registers nothing again.
 */
export declare function sameHostFonts(a: HostFontsOption, b: HostFontsOption): boolean;
