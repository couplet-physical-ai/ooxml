import type { ToolbarTabId } from '../toolbar-actions.js';
import type { ViewerPreferences } from '../viewer-preferences.js';
/**
 * Full PowerPoint "File > Options" parity model.
 *
 * Groups mirror the ten categories of PowerPoint's Options dialog. Values are
 * flat primitives per group so the dialog panes can be rendered generically
 * from `VIEWER_OPTIONS_SCHEMA` in every binding. The legacy six-toggle
 * `ViewerPreferences` surface stays supported via the mapping helpers below.
 */
export type ScreenTipStyle = 'descriptions' | 'plain' | 'off';
export type DisplayOptimization = 'appearance' | 'compatibility';
export type ImageResolutionPreset = 'highFidelity' | 'ppi330' | 'ppi220' | 'ppi150' | 'ppi96';
export type OpenDocumentsView = 'savedView' | 'normal' | 'outline' | 'slideSorter' | 'notes';
export type DefaultExportFormat = 'pptx' | 'pdf' | 'png';
export type QuickAccessPosition = 'above' | 'below';
export type FeedbackSoundScheme = 'modern' | 'classic';
export type OptionsPrintWhat = 'slides' | 'handouts' | 'notes' | 'outline';
export type OptionsPrintColorMode = 'color' | 'grayscale' | 'blackAndWhite';
export interface ViewerGeneralOptions {
    displayOptimization: DisplayOptimization;
    showMiniToolbar: boolean;
    enableLivePreview: boolean;
    collapseRibbonAutomatically: boolean;
    collapseSearchByDefault: boolean;
    screenTipStyle: ScreenTipStyle;
    userName: string;
    userInitials: string;
    showStartScreen: boolean;
    /**
     * Lets the user hand a local font file to the viewer so decks authored
     * with a font the browser lacks render with the real face.
     *
     * Off by default. The registration reads a file the user picks and adds it
     * to the page's font set for the session, which is a capability a host
     * embedding the viewer should opt into rather than inherit.
     */
    enableCustomFontUpload: boolean;
}
export interface ViewerProofingOptions {
    autoCorrectTwoInitialCapitals: boolean;
    autoCorrectCapitalizeFirstLetter: boolean;
    autoCorrectCapitalizeDayNames: boolean;
    autoCorrectSmartQuotes: boolean;
    autoCorrectHyphensToDash: boolean;
    autoCorrectFractions: boolean;
    autoCorrectOrdinals: boolean;
    ignoreUppercase: boolean;
    ignoreWordsWithNumbers: boolean;
    ignoreInternetAddresses: boolean;
    flagRepeatedWords: boolean;
    checkSpellingAsYouType: boolean;
    hideSpellingErrors: boolean;
}
/**
 * File > Options > Save.
 *
 * Font embedding deliberately has NO entry here. It is owned by the File >
 * Fonts panel, whose toggle is the one the save path reads (see
 * `render/font-embedding`: `describeFontEmbedding` decides the toggle's start
 * position and whether it can do anything at all, `embeddedFontSaveOptions`
 * turns it into the `PptxHandler.save()` slice). This group used to carry a
 * second `embedFonts` boolean, plus an `embedAllFontCharacters` companion, and
 * neither was read by anything: the pane moved a switch that changed no saved
 * byte, while the panel next door moved the real one. Two switches for one
 * setting, one of them lying, is worse than one switch in a less
 * PowerPoint-shaped place.
 */
export interface ViewerSaveOptions {
    autoSave: boolean;
    autoRecoverIntervalMinutes: number;
    keepLastAutoRecoveredVersion: boolean;
    defaultExportFormat: DefaultExportFormat;
    cacheRetentionDays: number;
    clearCacheOnClose: boolean;
}
export interface ViewerAccessibilityOptions {
    /** Browser speech-recognition language; automatic follows the browser language. */
    subtitleLanguage?: string;
    showAccessibilityStatus: boolean;
    feedbackWithSound: boolean;
    soundScheme: FeedbackSoundScheme;
    showShortcutKeysInScreenTips: boolean;
    reducedMotion: boolean;
}
export interface ViewerAdvancedOptions {
    autoSelectEntireWord: boolean;
    allowTextDragAndDrop: boolean;
    maximumUndoSteps: number;
    useSmartCutAndPaste: boolean;
    showPasteOptionsButton: boolean;
    imageDefaultResolution: ImageResolutionPreset;
    doNotCompressImages: boolean;
    chartPropertiesFollowDataPoint: boolean;
    recentPresentationsCount: number;
    showVerticalRuler: boolean;
    showGrid: boolean;
    snapToGrid: boolean;
    disableHardwareAcceleration: boolean;
    /**
     * Force every opt-in interactive 3D scene (SmartArt, bar/line/area/pie/
     * surface charts) to fall back to its flat 2D rendering, even when the
     * host has enabled that scene via its own `smartArt3D`/`*Chart3D` prop.
     * A host opting in says "this deck may want 3D"; this is the viewer
     * user's own override for when the WebGL scenes it renders are too much
     * for their machine. See `resolve3DRenderingFlags`.
     */
    disable3DRendering: boolean;
    /**
     * `p:animEffect/@filter="pixelate"` defaults to snapping the element to
     * its end state (`cutIn`/`cutOut`), matching PowerPoint's own behaviour
     * (COM `CreateVideo` frame-diffing shows PowerPoint performs no animation
     * at all for this filter value). This turns on the blocky mosaic reveal
     * this renderer can build instead, for a viewer that would rather show
     * something animating than PowerPoint's own instant swap. See
     * `resolveFilterEffect` in `animation-filter-effects.ts` and
     * `docs/guide/visual-effects.md`.
     */
    pixelateMosaicAnimation: boolean;
    openDocumentsView: OpenDocumentsView;
    slideShowShowMenuOnRightClick: boolean;
    slideShowShowPopupToolbar: boolean;
    slideShowPromptKeepInkAnnotations: boolean;
    slideShowEndWithBlackSlide: boolean;
    printInBackground: boolean;
    printHighQuality: boolean;
    printUseMostRecentSettings: boolean;
    printWhat: OptionsPrintWhat;
    printColorMode: OptionsPrintColorMode;
    printHiddenSlides: boolean;
    printScaleToFit: boolean;
    printFrameSlides: boolean;
    /** File > Save as PDF: include slides marked hidden (PowerPoint's "Include hidden slides"). */
    pdfIncludeHiddenSlides: boolean;
    /** File > Save as PDF: one picture per slide (the earlier export) instead of vector pages. */
    pdfSlidesAsPictures: boolean;
}
export interface ViewerRibbonOptions {
    /** Ribbon tabs unticked in Customize Ribbon. The File tab can never be hidden. */
    hiddenTabIds: ToolbarTabId[];
}
export interface ViewerQuickAccessOptions {
    visible: boolean;
    position: QuickAccessPosition;
    showCommandLabels: boolean;
    /** Ordered ids from `QUICK_ACCESS_COMMAND_CATALOG`. */
    commandIds: string[];
}
export interface ViewerTrustOptions {
    openInProtectedView: boolean;
    allowExternalContent: boolean;
    /** Download fonts that are neither installed nor embedded (the Google Fonts fallback). */
    allowFontDownloads: boolean;
    confirmExternalHyperlinks: boolean;
}
export interface ViewerOptions {
    general: ViewerGeneralOptions;
    proofing: ViewerProofingOptions;
    save: ViewerSaveOptions;
    accessibility: ViewerAccessibilityOptions;
    advanced: ViewerAdvancedOptions;
    ribbon: ViewerRibbonOptions;
    quickAccess: ViewerQuickAccessOptions;
    trust: ViewerTrustOptions;
}
export type ViewerOptionsGroupId = keyof ViewerOptions;
export type ViewerOptionPrimitive = boolean | number | string;
export declare const DEFAULT_VIEWER_OPTIONS: ViewerOptions;
declare function cloneOptions(options: ViewerOptions): ViewerOptions;
export type StoredViewerOptions = {
    [G in ViewerOptionsGroupId]?: Partial<ViewerOptions[G]>;
};
/** Merge a persisted partial over the defaults, dropping unknown keys. */
export declare function mergeViewerOptions(stored: StoredViewerOptions | undefined): ViewerOptions;
/** Sparse diff of `options` against the defaults, for lean persistence. */
export declare function diffViewerOptions(options: ViewerOptions): StoredViewerOptions;
/** Project the full options model onto the legacy six-toggle preferences surface. */
export declare function viewerOptionsToPreferences(options: ViewerOptions): ViewerPreferences;
/** Apply a legacy preference toggle back onto the options model. */
export declare function applyPreferenceToOptions(options: ViewerOptions, key: keyof ViewerPreferences, value: boolean): ViewerOptions;
export { cloneOptions as cloneViewerOptions };
//# sourceMappingURL=viewer-options.d.ts.map