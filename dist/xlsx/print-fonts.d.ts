import { type HostFont } from '../fonts/host-font-keys.js';
/** How long printing waits for the frame's faces before it prints anyway. */
export declare const PRINT_FONT_WAIT_MS = 3000;
/** `@font-face` rules for `fonts` (the shared `hostFontFaceCss`, which skips `FontFace`s). */
export declare function printFontCss(fonts: readonly HostFont[]): string;
/** `html` (a `buildPrintHtml` document) with the rules for `fonts` at the end of its head. */
export declare function withPrintFonts(html: string, fonts: readonly HostFont[]): string;
/**
 * Adds the `FontFace` entries of `fonts` to the print document's set, then resolves once every
 * face it holds has loaded (or failed), or after {@link PRINT_FONT_WAIT_MS}; at once when there is
 * nothing to wait for. The frame takes the faces with it when it is removed.
 */
export declare function printFontsLoaded(doc: Document, fonts?: readonly HostFont[]): Promise<void>;
/** A print's document with the host's `fonts`, and the wait `printHtml` runs before printing. */
export declare function printWithFonts(html: string, fonts: readonly HostFont[]): [string, (doc: Document) => Promise<void>];
/**
 * Print Preview's frame with the host's `fonts`: the document with their rules (loaded into the
 * frame when there are any), and their `FontFace`s added to the frame's set after each load.
 * Returns what {@link printWithFonts} does, for the dialog's Print button.
 */
export declare function previewFonts(frame: HTMLIFrameElement, html: string, fonts: readonly HostFont[]): [string, (doc: Document) => Promise<void>];
