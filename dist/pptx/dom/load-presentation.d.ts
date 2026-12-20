import type { ParsedTableStyleMap, PptxAppProperties, PptxCommentAuthor, PptxCompatibilityWarning, PptxCoreProperties, PptxCustomProperty, PptxCustomShow, PptxEmbeddedFont, PptxHandlerLoadOptions, PptxHandoutMaster, PptxHeaderFooter, PptxLoadLimits, PptxModernCommentAuthor, PptxModifyVerifier, PptxNotesMaster, PptxPresentationProperties, PptxSection, PptxSlide, PptxSlideMaster, PptxTagCollection, PptxThemeColorScheme, PptxThemeFontScheme, PptxThemeFormatScheme, PptxThemeOption, PptxViewProperties, SignatureSummary } from 'ooxml-core/pptx';
import { PptxHandler } from 'ooxml-core/pptx';
import type { CanvasSize, SlideSizeEmu } from '../index.js';
export { resolveMediaUrls } from '../index.js';
/**
 * The vanilla load pipeline: parse a `.pptx` buffer with `pptx-viewer-core`'s
 * `PptxHandler` and resolve all media / picture URLs, exactly like the Vue
 * binding's `useLoadContent` (minus the framework reactivity). Chart data
 * enrichment happens inside `PptxHandler.load` (core's slide loader calls
 * `enrichChartData` for every chart), so loaded chart elements arrive
 * render-ready here too.
 */
export interface LoadedPresentation {
    /** The live handler (owns the archive; caller must `dispose()` it). */
    handler: PptxHandler;
    /** Parsed slides with image/media URLs patched in. */
    slides: PptxSlide[];
    /** Parsed presentation sections. */
    sections: PptxSection[];
    presentationProperties: PptxPresentationProperties;
    /**
     * View properties (`ppt/viewProps.xml`, `p:viewPr`): grid spacing, snap /
     * guide toggles, last view, splitter state, etc. `gridSpacing` lives here,
     * NOT on `presentationProperties` -- `p:gridSpacing` is a child of
     * `p:viewPr`, and a real PowerPoint file never populates it under
     * `p:presentationPr`.
     */
    viewProperties?: PptxViewProperties;
    headerFooter: PptxHeaderFooter;
    firstSlideNumber?: number | undefined;
    coreProperties?: PptxCoreProperties;
    appProperties?: PptxAppProperties;
    customProperties: PptxCustomProperty[];
    customShows: PptxCustomShow[];
    /** Office 2021 (p188) comment authors, for the `@`-mention typeahead. */
    modernCommentAuthors: PptxModernCommentAuthor[];
    /** Legacy `ppt/commentAuthors.xml` authors, mapped into the typeahead too. */
    commentAuthors: PptxCommentAuthor[];
    embeddedFonts: PptxEmbeddedFont[];
    /**
     * The verified state of the deck's digital signatures, absent when it carries none. Show the
     * deck as signed only through `signatureStatusView` (render), never from the parts alone.
     */
    signatures: SignatureSummary | undefined;
    isPasswordProtected: boolean;
    /** Slide canvas size in CSS px. */
    canvasSize: CanvasSize;
    /**
     * `p:sldSz` verbatim, in EMU. Kept even when it matches no preset so a save
     * re-emits the authored dimensions rather than a lossy pixel round-trip.
     */
    slideSize?: SlideSizeEmu;
    /** Archive-path to displayable URL map for media + poster frames. */
    mediaDataUrls: Map<string, string>;
    /** Presentation theme colours used by scheme-based rendering. */
    colorScheme?: PptxThemeColorScheme;
    /** Presentation theme fonts used by table-style font resolution. */
    fontScheme?: PptxThemeFontScheme;
    /** Presentation theme format scheme, for table styles' theme fill and line references. */
    formatScheme?: PptxThemeFormatScheme;
    /** The theme part's name, seeding the inspector's THEME EDITOR card. */
    themeName?: string;
    /** Tag collections from `ppt/tags/*.xml` (inspector TAGS card). */
    tagCollections: PptxTagCollection[];
    /** Parsed presentation table styles keyed by style id. */
    tableStyleMap?: ParsedTableStyleMap;
    /** `ppt/tableStyles.xml`'s `<a:tblStyleLst @def>` default style GUID. */
    tableStylesDefaultId?: string;
    slideMasters: PptxSlideMaster[];
    /** Theme parts discovered in the package (inspector THEME card). */
    themeOptions: PptxThemeOption[];
    notesMaster?: PptxNotesMaster;
    handoutMaster?: PptxHandoutMaster;
    hasMacros: boolean;
    notesCanvasSize?: CanvasSize;
    /** Blob URLs created during the load; revoke them when replacing/destroying. */
    blobUrls: string[];
    /**
     * Write-protection verifier from `p:modifyVerifier` (`presentation.xml`).
     * Feeds `readOnlyRecommendation`: its presence means editing requires a
     * password this viewer never asks for.
     */
    modifyVerifier?: PptxModifyVerifier;
    /**
     * Deck-level compatibility warnings (`data.warnings`, distinct from each
     * slide's own `warnings`): unmodelled markup, lossy save fallbacks, etc.
     * reported by core's `PptxCompatibilityService`. Feeds
     * `compatibilityWarningToasts` alongside every slide's `warnings`.
     */
    warnings: PptxCompatibilityWarning[];
}
export interface LoadPresentationOptions {
    /** Preserve the source separately on recovery. */
    recoveryCopy?: boolean;
    /** Bound the expanded archive for embedded viewers. */
    maxUncompressedBytes?: number;
    /**
     * The host `limits` option, passed to `PptxHandler.load` as is: unset keeps
     * the core defaults. A deck over a limit rejects with a load-limit error
     * (see `pptxLoadErrorMessage`).
     */
    limits?: PptxLoadLimits;
    /**
     * Trust Center > "Allow external content" (default false, matching core's
     * own SSRF/privacy-safe default). When false, `PptxHandler.getImageData`
     * silently drops `http(s)://` image references instead of fetching them.
     */
    allowExternalImages?: boolean;
    /**
     * Called as soon as core has parsed the slides (`PptxHandlerLoadOptions.onSlidesParsed`),
     * before the rest of the deck loads and its media and pictures resolve, so a
     * host can start work that needs only the slides (the deck's webfont
     * download, `prepareDeckWebfonts`) while they do.
     */
    onSlidesParsed?: PptxHandlerLoadOptions['onSlidesParsed'];
    /** Paint read-only previews using the same archive that will back the editor. */
    onSlideLoaded?: (handler: PptxHandler, progress: Parameters<NonNullable<PptxHandlerLoadOptions['onSlideLoaded']>>[0]) => void | Promise<void>;
}
export declare function loadPresentation(buffer: ArrayBuffer, options?: LoadPresentationOptions): Promise<LoadedPresentation>;
/** Revoke every `blob:` URL in the list (safe for data: URLs, which are skipped). */
export declare function revokeBlobUrls(urls: Iterable<string>): void;
//# sourceMappingURL=load-presentation.d.ts.map