/**
 * The `fonts` option of `<xlsx-editor>`: font files the host supplies (see `fonts/host-fonts`).
 * They are added to the element's document `FontFaceSet` as soon as the option is set, `load()`
 * waits for them before a workbook is first shown, and once a change settles the grid measures
 * text again and repaints (through the shared coalesced remeasure, never a `loadingdone` event a
 * face built from bytes may not fire). The faces leave the page when the option changes and when
 * the element stays disconnected, and come back when it is connected again. Printing gets the
 * byte entries as `@font-face` rules of the print document (`print.ts`), which has its own set,
 * and the `FontFace` entries added to that set (`print-fonts.ts`).
 * The shared registration code loads on first use, so a workbook without host fonts never
 * downloads it; the families are named for the webfont lookup at once
 * (`fonts/font-set-events`), so none is requested from Google Fonts while that code loads.
 *
 * @module xlsx/host-fonts
 */
import type { HostFont, HostFontsOption, HostFontsResult } from '../fonts/host-fonts.js';
export interface XlsxHostFontsHost {
    readonly host: HTMLElement;
    /** Measures text again and repaints, coalesced (the webfont fallback's `schedule`). */
    relayout(): void;
}
/** The entries the print paths of `host` use (none without host fonts). */
export declare function hostPrintFontsOf(host: HTMLElement): Promise<HostFont[]>;
export declare class XlsxHostFonts {
    #private;
    constructor(owner: XlsxHostFontsHost);
    /** The host's value, as given. */
    get option(): HostFontsOption;
    /** Registers `value` (unless the element is away) and lays text out again once it settles. */
    set option(value: HostFontsOption);
    /** The latest registration, settled (what `load()` waits for). Never rejects. */
    get ready(): Promise<HostFontsResult>;
    /** Families registered and loaded. */
    get families(): readonly string[];
    /**
     * The entries a print document can use: the byte and local URL entries as files (written as
     * `data:` rules), then the `FontFace` entries (added to its set), see `print-fonts.ts`.
     */
    printFonts(): Promise<HostFont[]>;
    /** The element left the page for good: remove the faces until it is connected again. */
    park(): void;
    /** The element is connected (again): register the option it holds. */
    resume(): void;
}
