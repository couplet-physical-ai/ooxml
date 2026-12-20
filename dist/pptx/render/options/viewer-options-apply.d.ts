import type { PrintSettings } from '../../export/print-document.js';
import type { ToolbarTabDefinition } from '../toolbar-actions.js';
import type { ImageResolutionPreset, ViewerOptions } from './viewer-options.js';
/**
 * Pure helpers that translate File > Options values into the behaviors the
 * bindings actually wire: history depth, autosave cadence, tooltips, ribbon
 * visibility, print defaults, image export quality, and protected view.
 */
/** Maximum undo steps for `EditorHistory({ maxDepth })`. */
export declare function resolveHistoryDepth(options: ViewerOptions): number;
/** AutoRecover cadence in seconds, honoring the shared minimum. */
export declare function resolveAutosaveIntervalSeconds(options: ViewerOptions): number;
/**
 * Tooltip text for a chrome control under the current ScreenTip style:
 * `off` suppresses tooltips entirely, `plain` drops the description, and
 * shortcut hints append only while Accessibility > shortcut keys is on.
 */
export declare function resolveScreenTip(options: ViewerOptions, label: string, description?: string, shortcut?: string): string | undefined;
/** Ribbon tabs after Customize Ribbon hiding; the File tab always survives. */
export declare function resolveVisibleRibbonTabs(options: ViewerOptions, tabs?: readonly ToolbarTabDefinition[]): ToolbarTabDefinition[];
/**
 * Seed for print dialogs when "use the following print settings" is chosen;
 * `undefined` keeps each dialog's own most-recent settings (PowerPoint's
 * "Use the most recently used print settings").
 */
export declare function resolveDefaultPrintSettings(options: ViewerOptions): Partial<PrintSettings> | undefined;
/** Target raster density in ppi for image export; `undefined` = lossless/high fidelity. */
export declare function resolveImageResolutionPpi(preset: ImageResolutionPreset): number | undefined;
/** Raster scale multiplier relative to the standard 96 ppi CSS pixel grid. */
export declare function resolveImageResolutionScale(options: ViewerOptions): number;
/** How File > Save as PDF writes the file (Options > Advanced > Save as PDF). */
export interface PdfExportSettings {
    /** `vector` is paths and real text with embedded fonts; `pictures` is one image per slide. */
    mode: 'vector' | 'pictures';
    includeHiddenSlides: boolean;
}
/** The PDF export settings every binding's PDF command reads. */
export declare function resolvePdfExportSettings(options: ViewerOptions): PdfExportSettings;
/** Whether the viewer should open documents read-only until editing is enabled. */
export declare function shouldOpenInProtectedView(options: ViewerOptions): boolean;
/** Whether following an external hyperlink should ask for confirmation first. */
export declare function shouldConfirmExternalHyperlink(options: ViewerOptions, href: string): boolean;
/** The six opt-in interactive-3D scene flags every binding exposes as host props. */
export interface Rendering3DFlags {
    smartArt3D: boolean;
    surfaceChart3D: boolean;
    barChart3D: boolean;
    lineChart3D: boolean;
    areaChart3D: boolean;
    pieChart3D: boolean;
}
/**
 * AND every host-supplied 3D opt-in flag with the viewer user's own
 * Options > Advanced > "Disable 3D rendering" override.
 *
 * The host prop says "this deck may render its 3D scenes"; a viewer user on
 * underpowered hardware needs a way to fall back to the flat 2D rendering
 * regardless of what the host wired up. Each binding should pass its raw
 * host props through this before feeding them to the SmartArt3D/*Chart3D
 * context/provider/service that actually gates the WebGL scenes, so the
 * override reaches every one of them uniformly instead of being wired (or
 * missed) six separate times.
 */
export declare function resolve3DRenderingFlags(hostFlags: Rendering3DFlags, options: ViewerOptions): Rendering3DFlags;
/** CSS class list for the viewer root reflecting display-affecting options. */
export declare function resolveOptionRootClasses(options: ViewerOptions, prefix: string): string[];
/**
 * Whether a successful, explicit save should discard the AutoRecover
 * snapshot for the deck just saved.
 *
 * PowerPoint's default behavior: once the user has saved, the snapshot that
 * existed to recover unsaved work is stale (the file on disk already has it),
 * so it is dropped. Options > Save > "Keep the last autosaved version if I
 * close without saving" flips that off: the snapshot survives a successful
 * save too, in case the user wants to roll back to it later.
 */
export declare function shouldDiscardAutosaveOnSuccessfulSave(options: ViewerOptions): boolean;
/** Whether Options > Save > "clear cache on close" should wipe recovery snapshots for this deck. */
export declare function shouldClearAutosaveCacheOnClose(options: ViewerOptions): boolean;
/** The subset of an autosave record's metadata age-based pruning needs. */
export interface AutosaveSnapshotAge {
    readonly key: string;
    readonly timestamp: number;
}
/**
 * Snapshot keys older than Options > Save > "cache retention" (days), for
 * periodic pruning. A non-positive or non-finite retention value prunes
 * nothing rather than everything, since it means the option could not be
 * read rather than "retain 0 days".
 */
export declare function resolveExpiredAutosaveSnapshots(snapshots: readonly AutosaveSnapshotAge[], options: ViewerOptions, now?: number): string[];
/** Play the Accessibility > "feedback with sound" cue for a completed action. */
export declare function playFeedbackSound(options: ViewerOptions): void;
//# sourceMappingURL=viewer-options-apply.d.ts.map