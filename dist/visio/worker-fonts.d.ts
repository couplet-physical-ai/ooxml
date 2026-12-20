/**
 * The host's `fonts` for the edit worker, so the `TEXTWIDTH` and `TEXTHEIGHT` an edit computes
 * use the faces the page draws with. A worker has its own `FontFaceSet` and sees none of the
 * page's faces, so each edit request carries them (the worker lives for one edit, so a change of
 * the option reaches the next edit and nothing has to be removed):
 *
 * - byte and URL entries go as they are, and the worker registers them in its own set
 *   (`createHostFonts` over `self.fonts`), where its OffscreenCanvas measures with them;
 * - a `FontFace` cannot be posted (it is not cloneable) and its bytes cannot be read back, so the
 *   page measures it: each code point's unkerned advance in each style, and the width of each run
 *   of shaped letters (Arabic, Indic, ...), at the reference size the worker's measurer uses
 *   (`fonts/reference-measure`). The worker adds those advances up, which is what Visio's
 *   TEXTWIDTH does. The request carries printable ASCII, Latin-1, Latin
 *   Extended-A, common punctuation and every character the edit itself carries; for any other
 *   character the drawing's text needs (saved text, fields, formula results), the worker asks the
 *   page ({@link topUpAdvances}) and runs the edit again (`runMeasured` in `text-measurer.ts`).
 *
 * Loaded on first use, so an editor without host fonts never downloads it.
 *
 * @module visio/worker-fonts
 */
import type { VisioEdit } from 'ooxml-core/visio';
import type { PdfFontFile } from 'ooxml-core/pdf/write';
import { type FontUrlSource, type HostFont } from '../fonts/host-font-keys.js';
/** One family and style's advances, per px of font size, by character. */
export interface FaceAdvances {
    family: string;
    bold: boolean;
    italic: boolean;
    widths: Record<string, number>;
}
/** What an edit request carries for the host's fonts. */
export interface WorkerFonts {
    /** Byte and URL entries, registered in the worker's own set. */
    files: (PdfFontFile | FontUrlSource)[];
    /** The advances the page measured for its `FontFace` entries. */
    advances: FaceAdvances[];
}
/**
 * The advances of the loaded `faces` of `doc`'s set for `characters` (one code point each, or a
 * whole run of shaped letters, which Visio measures as one piece), in every style. Empty without
 * a canvas.
 */
export declare function measureFaceAdvances(faces: readonly FontFace[], characters: Iterable<string>, doc: Document): FaceAdvances[];
/**
 * The advances of the host's `FontFace` entries for the characters the worker asked for (`needs`
 * is the worker's message, checked here), so it can run the edit again with them.
 */
export declare function topUpAdvances(fonts: readonly HostFont[], needs: unknown, doc: Document | undefined): FaceAdvances[];
/** The request's fonts for `fonts`, or `undefined` when there is nothing to send. */
export declare function workerFonts(fonts: readonly HostFont[], edits: readonly VisioEdit[], doc: Document | undefined): WorkerFonts | undefined;
