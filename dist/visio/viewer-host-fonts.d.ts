/**
 * The `fonts` option of one `<visio-viewer>`: the host's font files, registered in the viewer's
 * document while it is connected (`fonts/host-fonts`), awaited before a loaded drawing is first
 * shown, laid out again once a change has loaded, and handed to File > Export > PDF.
 *
 * @module visio/viewer-host-fonts
 */
import type { PdfFontFile } from 'ooxml-core/pdf/write';
import { type HostFontsOption } from '../fonts/host-fonts.js';
/**
 * How long a loaded drawing waits for the host's faces before it is shown anyway (a URL source
 * on a slow server must not hold the drawing back). Faces that load later redraw the page.
 */
export { HOST_FONTS_WAIT_MS } from '../fonts/host-fonts.js';
export declare class ViewerHostFonts {
    #private;
    private readonly relayout;
    /**
     * `fontSet` is the viewer's own document's set; `relayout` measures and paints text again, and
     * runs once every change of the registered faces has settled.
     */
    constructor(fontSet: () => FontFaceSet | null | undefined, relayout: () => void);
    get option(): HostFontsOption;
    /** Replace the host's fonts; the same files again (a re-render) change nothing. */
    set option(value: HostFontsOption);
    /** Families registered and loaded. */
    get families(): readonly string[];
    /**
     * What a loaded drawing waits for before its text is first laid out: the latest registration,
     * bounded by `HOST_FONTS_WAIT_MS`; `undefined` when the host supplied no fonts.
     */
    beforeShow(): Promise<unknown> | undefined;
    /** The PDF fonts: the host's byte (and local URL) entries first, then `extra` (`pdfFonts`). */
    pdfFonts(extra: readonly PdfFontFile[]): Promise<PdfFontFile[]>;
    /** The viewer was connected (again): register the option's faces. */
    connect(): void;
    /** The viewer left the page: its faces go with it until it is connected again. */
    disconnect(): void;
    /** The viewer was destroyed: remove every face for good. */
    dispose(): void;
}
