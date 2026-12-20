import { type VisioDocument } from 'ooxml-core/visio';
import { type GoogleFontsOption } from 'ooxml-core/text';
import { type WebfontReadiness } from '../fonts/webfonts-browser.js';
import { prepareWebfontsLazily } from '../fonts/webfonts-lazy.js';
/** The managed `<link>` id of the first viewer in a document; later ones add a number. */
export declare const VISIO_WEBFONT_LINK_ID = "visio-viewer-webfonts";
/**
 * The `googleFonts` webfont fallback of one `<visio-viewer>`: which CSS2 base the host's option
 * and the reader's Trust Center choice resolve to (both unset means off, unlike PowerPoint), and
 * the managed `<link>` in the host
 * document's head (a shadow root's `@font-face` rules would not apply). Each viewer owns its own
 * link, so two viewers on one page never remove each other's faces.
 */
export declare class ViewerWebfonts {
    #private;
    private readonly host;
    private readonly prepare;
    readonly linkId: string;
    constructor(host: () => Document, prepare?: typeof prepareWebfontsLazily);
    get option(): GoogleFontsOption | undefined;
    set option(value: GoogleFontsOption | undefined);
    /** The reader's Trust Center choice, used only while the host left `option` unset. */
    get readerAllows(): boolean;
    set readerAllows(value: boolean);
    /**
     * The CSS2 base requested, or `null` when the fallback is off: the host's option when set,
     * else Google Fonts when the reader allowed downloads (`effectiveFontDownloads`).
     */
    base(): string | null;
    /**
     * Load the faces the drawing draws in families the reader has neither installed nor gets from
     * the bundled catalogue under another name. Resolves `undefined` when off, superseded or when
     * no webfont was needed; otherwise the readiness, after the bounded wait. Never rejects.
     */
    load(document: VisioDocument | null): Promise<WebfontReadiness | undefined>;
    /**
     * After a drawing edit (such as picking a new font): requests newly referenced faces only when
     * the drawing's font set changed since the last load.
     */
    loadIfChanged(document: VisioDocument | null): Promise<WebfontReadiness | undefined>;
    /**
     * Start downloading the faces the file declares before it is parsed (see `prefetchWebfonts`),
     * so they are usually ready when {@link load} waits. Never throws.
     */
    prefetch(bytes: Uint8Array | ArrayBuffer): void;
    /** Remove this viewer's stylesheet (option off, viewer destroyed). */
    remove(): void;
}
