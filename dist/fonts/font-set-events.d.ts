/**
 * The dependency-free part of the host font code (`host-fonts.ts`): loading one face, the signal
 * that the faces of a `FontFaceSet` changed, the bounded wait for host fonts, and the families the
 * host names for the webfont lookup. The reader's Custom fonts pane (`custom-fonts.ts`), the
 * webfont lookup and the code that only listens or waits use this, so they do not carry the host
 * option's code (Excel loads that on first use).
 *
 * @module fonts/font-set-events
 */
/**
 * Create and load a face, the step the Custom fonts pane and host fonts share. Rejects with what
 * `FontFace` rejects with when the source is not a font; resolves `null` when the environment
 * has no `FontFace`.
 */
export declare function loadFontFace(family: string, source: string | BufferSource, descriptors: FontFaceDescriptors): Promise<FontFace | null>;
/**
 * The event a `FontFaceSet` receives when host fonts were added to or removed from it. A face
 * built from bytes and loaded before it is added never makes the set fire `loadingdone`, and a
 * removed face fires nothing, so code that measures text again on `loadingdone` listens with
 * {@link onFontSetChange}, which hears both.
 */
export declare const FONT_SET_CHANGE_EVENT = "ooxml-fontschange";
/**
 * Call `listener` when `set` finishes loading faces (`loadingdone`) or host fonts change in it
 * ({@link FONT_SET_CHANGE_EVENT}). Returns the unsubscribe function. Tolerates a missing set.
 */
export declare function onFontSetChange(set: FontFaceSet | null | undefined, listener: () => void): () => void;
/** Tell everything measuring with `set` (every editor of the page) that its faces changed. */
export declare function announceFontSetChange(set: FontFaceSet | null | undefined): void;
/**
 * How long a product waits for the host fonts before it shows a loaded file anyway. Byte entries
 * settle at once; this bounds a URL entry on a slow server, whose face then arrives with a relayout.
 */
export declare const HOST_FONTS_WAIT_MS = 3000;
/**
 * `fonts.ready`, or `timeoutMs` at most (see {@link HOST_FONTS_WAIT_MS}); at once without
 * `fonts`. Never rejects. A face still loading after that arrives through the change path.
 */
export declare function hostFontsSettled(fonts: {
    readonly ready: Promise<unknown>;
} | null | undefined, timeoutMs?: number): Promise<void>;
type NamedFonts = readonly ({
    readonly family?: unknown;
} | null | undefined)[];
/**
 * Record the families the host's `fonts` option names for `owner`, from the moment it is set;
 * `null` or an empty list forgets them. The webfont lookup of every product skips them
 * ({@link isHostFontFamily}, `selectWebfontCandidates`), so a family the host supplies is never
 * requested from Google Fonts: not while its file loads (a canvas cannot tell a face that has not
 * loaded yet from a missing one), not before Excel has loaded its registration code, and not when
 * a URL entry outlasts the bounded wait. A family whose entry fails to load stays named: the host
 * chose to supply it, so it falls back to the substitutes.
 */
export declare function nameHostFonts(owner: object, fonts: NamedFonts | null | undefined): void;
/** Whether the `fonts` option of any editor on the page names `family`. */
export declare const isHostFontFamily: (family: string) => boolean;
export {};
