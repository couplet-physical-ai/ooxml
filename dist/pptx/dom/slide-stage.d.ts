import type { ParsedTableStyleMap, PptxChartData, PptxElement, PptxSlide, PptxThemeColorScheme, PptxThemeFontScheme, PptxThemeFormatScheme } from 'ooxml-core/pptx';
import type { CanvasSize, ChartPartRef, ElementAnimationState, FieldSubstitutionContext, SlideFindHighlights, ZoomNavigationTarget } from '../index.js';
import type { ElementRenderErrorHandler, ElementRenderFailures } from '../index.js';
import type { Translator } from '../i18n/translator.js';
import type { ChartPartSelection, ElementRenderContext, ElementRendererRegistry } from './types.js';
export interface SlideStageOptions {
    /** Accessible reading surface with media controls, without authoring overlays. */
    reading?: boolean;
    document: Document;
    slide: PptxSlide;
    /**
     * This viewer draws the deck's linked web content (`resolveExternalContentView`). Unless it
     * is `true` the stage draws the slide through `withholdLinkedContent`, so nothing it renders
     * makes the browser contact the linked servers. Callbacks still receive the model's own
     * elements.
     */
    linkedContent?: boolean | undefined;
    canvasSize: CanvasSize;
    mediaDataUrls: ReadonlyMap<string, string>;
    /** Optional presentation theme colour scheme for element renderers. */
    colorScheme?: PptxThemeColorScheme;
    /** Optional presentation theme font scheme for table-style font resolution. */
    fontScheme?: PptxThemeFontScheme;
    /** Optional presentation theme format scheme for table-style theme references. */
    formatScheme?: PptxThemeFormatScheme;
    /** Optional parsed table-style definitions for theme-aware table rendering. */
    tableStyleMap?: ParsedTableStyleMap;
    fieldContext?: FieldSubstitutionContext;
    /** The Find bar's matches, marked in the elements' text (`findTextHighlightsByElement`). */
    findHighlights?: SlideFindHighlights;
    registry: ElementRendererRegistry;
    t: Translator;
    /** Scale applied via CSS transform (default 1). */
    scale?: number;
    /**
     * Grid dot/line spacing in CSS px for the View > Grid overlay (`.pptxv-showGrid`),
     * derived by the caller from the deck's authored `viewProperties.gridSpacing`
     * via `computeGridSpacingPx`. Defaults to 10px (this binding's existing grid
     * step) when omitted.
     */
    gridSpacingPx?: number;
    /** Opt-in WebGL SmartArt renderer flag; see `PptxViewerOptions.smartArt3D`. */
    smartArt3D?: boolean;
    /**
     * Opt-in interactive WebGL surface-chart renderer flag; see
     * `PptxViewerOptions.surfaceChart3D`.
     */
    surfaceChart3D?: boolean;
    /**
     * Opt-in interactive WebGL bar3D-chart renderer flag; see
     * `PptxViewerOptions.barChart3D`.
     */
    barChart3D?: boolean;
    /**
     * Opt-in interactive WebGL line3D-chart renderer flag; see
     * `PptxViewerOptions.lineChart3D`.
     */
    lineChart3D?: boolean;
    /**
     * Opt-in interactive WebGL area3D-chart renderer flag; see
     * `PptxViewerOptions.areaChart3D`.
     */
    areaChart3D?: boolean;
    /**
     * Opt-in interactive WebGL pie3D-chart renderer flag; see
     * `PptxViewerOptions.pieChart3D`.
     */
    pieChart3D?: boolean;
    /** True only for the live presentation stage; see `ElementRenderContext.presenting`. */
    presenting?: boolean;
    /** Full deck and active index used by presentation Zoom elements. */
    slides?: readonly PptxSlide[];
    currentSlideIndex?: number;
    onZoomClick?: (target: ZoomNavigationTarget, returnSlideIndex: number) => void;
    onSmartArtNodeTextChange?: (element: PptxElement, nodeId: string, text: string) => void;
    onSmartArtNodeFillChange?: (element: PptxElement, nodeId: string, fill: string) => void;
    /** See `ElementRenderContext.onChartPointChange`. */
    readonly onChartPointChange?: (element: PptxElement, chartData: PptxChartData) => void;
    /** See `ElementRenderContext.onTableResizeColumns`. */
    readonly onTableResizeColumns?: (element: PptxElement, widths: number[]) => void;
    /** See `ElementRenderContext.onTableResizeRow`. */
    readonly onTableResizeRow?: (element: PptxElement, rowIndex: number, height: number) => void;
    /** See `ElementRenderContext.chartPartSelection`. */
    readonly chartPartSelection?: ChartPartSelection | null;
    /** See `ElementRenderContext.onChartPartSelect`. */
    readonly onChartPartSelect?: (element: PptxElement, part: ChartPartRef) => void;
    /** See `ElementRenderContext.selectedElementIds`. */
    readonly selectedElementIds?: ReadonlySet<string>;
    /**
     * True only for the main (interactive) canvas, never the thumbnail rail.
     * Marks every rendered element (recursively, including group children) with
     * `data-pptx-element="true"` and the stage itself with
     * `role="region" aria-roledescription="slide"` - the framework-neutral e2e
     * test hooks the React/Vue/Angular bindings also emit. Defaults to `false`.
     */
    interactive?: boolean;
    /**
     * Keep the `data-element-id` marker on every rendered element. Defaults to
     * `true`. Pass `false` for a static stage (thumbnails, previews, sorter
     * tiles), whose copies would otherwise shadow the editing canvas in
     * `[data-element-id]` queries; `stageKeepsElementIds` decides it from the
     * stage's role. The markers are removed once the stage is assembled.
     */
    exposeElementIds?: boolean;
    /** Whether inherited layout/master nodes participate in editing. */
    templateEditing?: boolean;
    /** Per-element native-animation playback state (presentation mode only). */
    presentationStates?: ReadonlyMap<string, ElementAnimationState>;
    /**
     * Invoked with the built render context once the stage is assembled. Lets the
     * presentation playback re-render single elements (staged chart / SmartArt
     * build, `p:animClr` fill / stroke) in place without rebuilding the stage.
     */
    captureContext?: (context: ElementRenderContext) => void;
    /**
     * Reports an element omitted because its renderer threw (`console.error` when absent). The
     * failed element renders nothing; its neighbours and the stage still render.
     */
    onElementRenderError?: ElementRenderErrorHandler;
    /**
     * Failures remembered across rebuilds of the same surface, so an unchanged failed element is
     * neither retried nor reported again on every repaint (`createElementRenderFailures`).
     */
    elementRenderFailures?: ElementRenderFailures;
}
/**
 * Render one slide as a fixed-size stage: the resolved slide background plus
 * every element dispatched through the registry, scaled with a CSS transform
 * (`transform-origin: top left`), exactly like the other bindings' stages.
 *
 * The returned node is `canvasSize * scale` ON SCREEN but laid out at the
 * unscaled canvas size, so the caller should wrap it in a box sized to
 * `canvasSize * scale` (the viewer's stage host and thumbnails both do).
 */
export declare function renderSlideStage(options: SlideStageOptions): HTMLElement;
/**
 * Retire raw-DOM render subscriptions before removing/replacing a stage or host.
 * Idempotent; does not remove DOM, clear other viewers' caches or revoke URLs.
 */
export declare function disposePptxRenderStage(stage: Element): void;
//# sourceMappingURL=slide-stage.d.ts.map