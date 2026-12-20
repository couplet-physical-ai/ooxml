/**
 * presentation-file-kinds: the one place that answers "can the viewer open
 * this file?" and "what should the saved copy be called?".
 *
 * ## Why this is a shared decision and not five allow-lists
 *
 * The loader reads more formats than any single UI advertises. Legacy binary
 * `.ppt` (PowerPoint 97-2003) is the sharp example: `PptxHandler.load()` has
 * detected the OLE compound-file container and converted the binary deck
 * through the regular pptx pipeline for some time, but the product kept saying
 * it was unsupported, and a picker that filters the extension out makes a
 * working loader unreachable in practice. Whenever the loader learns a format,
 * exactly one list has to change.
 *
 * ## Read many, write several
 *
 * Input is a superset of output. We read presentations, shows, templates and add-ins,
 * legacy binary `.ppt` and portable `pptx-viewer-json`; we WRITE the OpenXML
 * family plus legacy binary `.ppt` (via `ooxml-core/src/pptx/core/ppt/writer/`,
 * a real MS-PPT/OLE2 encoder, not a stub). `savedPresentationFileName`
 * REPLACES the source extension with the extension of the format actually
 * being written rather than keeping the source's: a deck opened as
 * `report.pptx` and saved back as `.ppt` (or vice versa) must have its name
 * agree with its bytes, which is the kind of mismatch PowerPoint itself
 * refuses to open.
 *
 * This module deliberately imports nothing, so any layer (render, export, a
 * binding, a host app) can depend on it without risking an import cycle.
 *
 * @module render/presentation-file-kinds
 */
/**
 * Extensions the built-in file picker offers, in the order it offers them.
 *
 * `.ppt` is in the list because the loader genuinely handles it, not as a
 * courtesy: see `ooxml-core/src/pptx/core/ppt/` and the `ppt-import` integration
 * suite, which asserts a `.ppt` loads to the same model as the `.pptx` it was
 * exported from.
 */
export declare const PRESENTATION_OPEN_EXTENSIONS: readonly ['.pptx', '.ppsx', '.pptm', '.ppsm', '.potx', '.potm', '.ppam', '.ppt', '.odp', '.json'];
/** Comma-separated `accept` attribute for a presentation file input. */
export declare const PPTX_OPEN_ACCEPT: string;
/**
 * True when a picked / dropped file's name looks like something the loader can
 * open. Use this instead of a hand-rolled `endsWith` chain: a drop handler that
 * disagrees with the picker's `accept` list is a format that is supported by
 * mouse but not by drag, which is how `.ppt` stayed invisible.
 *
 * Extension-only, by design. The real answer comes from the container sniff in
 * `PptxHandler.load()`; this is only the cheap pre-filter a drop target needs
 * before it hands bytes to the loader.
 */
export declare function isSupportedPresentationFile(name: string | null | undefined): boolean;
/**
 * True for the binary PowerPoint 97-2003 family. `.ppt` itself is now also a
 * SAVE target (see {@link SavedPresentationFormat}); `.pps`/`.pot` (97-2003
 * show/template) remain read-only siblings sharing the same record format.
 */
export declare function isLegacyBinaryPresentation(name: string | null | undefined): boolean;
/** The formats the save path can produce. */
export type SavedPresentationFormat = import('ooxml-core/pptx').PptxSaveFormat;
/**
 * The stem of a presentation file name: directories and any loadable extension
 * removed. `C:\decks\report.ppt` becomes `report`; a name with no recognised
 * extension is kept whole, so `Untitled Presentation` survives intact rather
 * than losing everything after its last dot.
 */
export declare function presentationBaseName(sourceName: string | null | undefined, fallback?: string): string;
/**
 * The name a saved copy should be offered under: the source stem plus the
 * extension of the format actually being written.
 *
 * This is what turns `report.ppt` into `report.pptx` on a regular Save As,
 * and `report.pptx` into `report.ppt` when the user explicitly picks the
 * PowerPoint 97-2003 format. Keeping the source extension would mislabel the
 * bytes either way.
 */
export declare function savedPresentationFileName(sourceName: string | null | undefined, format?: SavedPresentationFormat): string;
//# sourceMappingURL=presentation-file-kinds.d.ts.map