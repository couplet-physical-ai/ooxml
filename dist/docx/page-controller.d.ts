import { ViewModes } from './view-modes.js';
import type { DocumentView } from './document-views.js';
import type { DocumentModel, SectionProperties, ThemeColorReference } from 'ooxml-core/docx';
import { type PageSetupValues } from 'ooxml-core/docx';
import type { EditorHost } from './editor-host.js';
import type { PrintLayoutController } from './print-layout-view.js';
import { currentSectionIndex, sectionsOf } from './section-commands.js';
import { type AnyWatermark } from './watermark-commands.js';
import { enableSlot, newHeaderFooterId, nextPartName, withSlot } from './header-footer-commands.js';
import type { RibbonAction } from './ribbon.js';
import type { StatusBar } from './status-bar.js';
import { type ZoomFit } from 'ooxml-core/docx/ui';
export interface PageControllerHost extends EditorHost {
    paper(): HTMLElement | undefined;
    toolbar(): HTMLElement | undefined;
    statusBar(): StatusBar | undefined;
    printLayout(): PrintLayoutController | undefined;
    printEditing?(active: boolean): void;
    beforeViewChange?(): void;
    configureRibbon?(): void;
    refreshEditable?(): void;
    refreshControls(): void;
    /** The author tracked changes are recorded under (Outline's tracked moves). */
    reviewAuthor?(): string;
    /** True while a collaboration session shares the body. */
    collaborating?(): boolean;
    /** `customization.forceTrackChanges`: Outline moves are tracked whatever the document says. */
    forcesTracking?(): boolean;
    /** The collaboration room's id generator, so new revisions and paragraphs never collide. */
    revisionIds?(): ((kind: string) => string) | undefined;
}
/** Page setup, section breaks, zoom, Web/Print Layout and printing. */
export declare class PageController {
    private readonly host;
    zoom: number;
    readonly views: ViewModes;
    get viewMode(): "draft" | "outline" | "print" | "read" | "web";
    /** True once the user picked a zoom; the automatic fit to a narrow viewport then stays out. */
    private userZoomed;
    private observed?;
    /** What the lazily loaded header and footer designs build on (so they share these modules). */
    readonly tools: {
        enableSlot: typeof enableSlot;
        newHeaderFooterId: typeof newHeaderFooterId;
        nextPartName: typeof nextPartName;
        withSlot: typeof withSlot;
        sectionsOf: typeof sectionsOf;
        currentSectionIndex: typeof currentSectionIndex;
    };
    constructor(host: PageControllerHost);
    /** Page setup applies to the section holding the selection, as in Word, and is undoable. */
    changePageSetup(key: Extract<RibbonAction, {
        type: 'page';
    }>['key'], value: string): void;
    /** Shows the selection's section settings in the Layout tab. */
    syncControls(): void;
    /** The section holding the selection, for the Page Setup dialog. */
    currentSection(): SectionProperties | undefined;
    /** Applies the Page Setup dialog to the current section as one undoable step. */
    applyPageSetupValues(values: PageSetupValues): void;
    /** Layout > More Columns, recorded as one undoable section edit. */
    applyColumns(columns: SectionProperties['columns'], footnoteColumns?: number): void;
    /** Layout > Line Numbers options, recorded as one undoable section edit. */
    applyLineNumberSettings(settings: SectionProperties['lineNumberSettings']): void;
    /** Design > Watermark: a text or picture watermark in every header (or none), one undoable step. */
    applyWatermark(spec: AnyWatermark | undefined): void;
    /** The document's current watermark, for the Watermark dialog. */
    currentWatermark(): AnyWatermark | undefined;
    /** Layout > Page Borders, recorded as one undoable section edit. */
    applyPageBorders(borders: SectionProperties['pageBorders']): void;
    /** Insert > Page Number: a PAGE field in the header or footer, creating the part when needed. */
    insertPageNumber(position: 'top' | 'bottom', align: 'left' | 'center' | 'right', style?: 'plain' | 'pageOfTotal', slot?: 'default' | 'first' | 'even'): boolean;
    /** Insert > Header / Footer: an empty part when the document has none. */
    insertHeaderFooter(kind: 'header' | 'footer', slot?: 'default' | 'first' | 'even'): boolean;
    /** Applies a change to the headers and footers of the model; false when it cannot be made. */
    changeHeaderFooter(change: (model: DocumentModel) => DocumentModel): boolean;
    /**
     * Design > Page Color (document-wide, undoable): hex with or without `#`, or `none` to clear. A
     * Theme Colors pick keeps its reference (`w:background/@w:themeColor`), so the page colour
     * follows a later theme change.
     */
    setPageColor(value: string, theme?: ThemeColorReference): void;
    /** Layout > Hyphenation: `auto` sets `w:autoHyphenation`, `none` clears it (document-wide, undoable). */
    setHyphenation(value: string): void;
    /** Header & Footer > Different Odd & Even Pages (document-wide, undoable). */
    toggleEvenOddHeaders(): void;
    insertSectionBreak(kind: 'nextPage' | 'continuous' | 'evenPage' | 'oddPage'): void;
    /** Records page geometry and section layout on the editor document as one undoable step. */
    private dispatchSections;
    /** Page size and margins from the model; one multi-column section also shows its columns. */
    refreshPageStyles(): void;
    /** Zoom to 100%, the page width or a whole page, from the section holding the selection. */
    zoomTo(mode: ZoomFit): void;
    /** Fit the current section in the available viewport, without changing the document view. */
    measureFit(mode: ZoomFit): number | undefined;
    /** A zoom the user chose (slider, ribbon, dialog, pinch); it ends the automatic fit. */
    setZoom(percent: number, sideBySide?: boolean): void;
    /**
     * Fits the page to the canvas width while the user has not chosen a zoom, so a phone or a narrow
     * window shows the whole page width (as Word for the web and mobile do) and the zoom returns to
     * 100% when the window grows. Runs on resize and orientation change.
     */
    autoFit(): void;
    private observeViewport;
    /** Two-finger pinch over the canvas zooms the page; one finger keeps scrolling. */
    private watchPinch;
    /** `sideBySide` lays Print Layout's pages out two across (View > Multiple Pages). */
    private applyZoom;
    setViewMode(mode: DocumentView): void;
    /** Re-lays out Print Layout after a model change (coalesced unless `immediate`, for a swapped document). */
    relayout(immediate?: boolean): void;
    print(): void;
}
