/**
 * custom-fonts.ts: registering a user-supplied font file with the document.
 *
 * Backs the opt-in "Custom fonts" pane under File > Options. The viewer cannot
 * render a family the browser has never heard of, so a deck authored with a
 * corporate face falls back to a substitute; letting the user hand the font
 * file over fixes that for the session.
 *
 * Nothing here is persisted: the registration lives in the page's font set and
 * disappears on reload. That is deliberate, because keeping a licensed font
 * binary in local storage is not ours to decide.
 *
 * @module render/custom-fonts
 */
/** Recognised font file extensions, in the order the file input advertises. */
export declare const CUSTOM_FONT_EXTENSIONS: readonly string[];
/** `accept` attribute for a font file input. */
export declare const CUSTOM_FONT_ACCEPT: string;
/** Style axes recovered from a font file's name. */
export interface CustomFontDescriptor {
    /** Family name, with the style suffix and separators stripped. */
    family: string;
    /** CSS `font-weight` for the face. */
    weight: string;
    /** CSS `font-style` for the face. */
    style: string;
}
/**
 * Derive a family name, weight and style from a font file's name.
 *
 * Foundries encode the face in the filename (`Inter-SemiBoldItalic.woff2`),
 * and registering every file under its full filename would give the user a
 * dropdown of near-duplicate families that never combine with the bold and
 * italic buttons. Splitting the axes out means the four files of a family all
 * register as one selectable name.
 *
 * @param fileName - The uploaded file's name, extension included.
 * @returns The descriptor; `family` is empty when the name carried nothing but
 *   style tokens, which callers should treat as unusable.
 *
 * @example
 * ```ts
 * deriveCustomFontDescriptor("Inter-SemiBoldItalic.woff2");
 * // => { family: "Inter", weight: "600", style: "italic" }
 * ```
 */
export declare function deriveCustomFontDescriptor(fileName: string): CustomFontDescriptor;
/** Outcome of a registration attempt. */
export interface CustomFontRegistration {
    family: string;
    descriptor: CustomFontDescriptor;
}
/** A new browser registration with an explicit lifetime; the original result shape stays valid. */
export interface OwnedCustomFontRegistration extends CustomFontRegistration {
    /** Remove this registration only; other documents' faces are untouched. Idempotent. */
    dispose(): void;
}
/**
 * Load a font file and add it to the document's font set.
 *
 * @param file - The user-selected font file.
 * @param target - Font set to add to; defaults to the ambient `document`.
 *   Injectable so tests and non-browser hosts can supply their own.
 * @returns The registered family, or `null` when the environment has no
 *   `FontFace` support or the filename yields no usable family.
 * @throws Whatever `FontFace.load` rejects with when the file is not a font,
 *   so callers can surface a message instead of silently doing nothing.
 */
export declare function registerCustomFont(file: File, target?: FontFaceSet): Promise<OwnedCustomFontRegistration | null>;
/** Session-owned browser fonts. A registration finishing after disposal is removed immediately. */
export declare function createFontFaceScope(target?: FontFaceSet): {
    register(file: File): Promise<OwnedCustomFontRegistration | null>;
    dispose(): void;
};
