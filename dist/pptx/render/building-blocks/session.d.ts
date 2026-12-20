/**
 * The framework-neutral session behind every binding's building-block `actions`: gating by
 * availability, the request lifecycle, the insert flows with their stale-target checks, hyperlink,
 * SmartArt, chart and equation operations, Find / Replace, layout apply / reset and the registered
 * action groups. A binding supplies one {@link BuildingBlockSessionPort} over its own editor (read
 * at call time, so operations that run long after they were handed out see the latest state) and
 * calls {@link PptxBuildingBlockSession.actions} from its reactive scope for the current object.
 *
 * DOM-free apart from `File`, which host pickers return.
 *
 * @module render/building-blocks/session
 */
import type { PptxElement, PptxLayoutOption, PptxSlide, SmartArtLayout } from 'ooxml-core/pptx';
import type { CanvasSize } from '../../types.js';
import type { BuildingBlockAvailabilityInput, BuildingBlockResult, HostFileLimits } from '../building-block-actions.js';
import type { InsertChartKind, InsertChartOptions } from '../insert-chart.js';
import type { BuildingBlockActionGroup, BuildingBlockActionGroupId, BuildingBlockGroupContext } from './action-groups.js';
import type { ViewerBuildingBlockActions } from './actions-types.js';
import type { BuildingBlockFindReplacePort } from './find-layout.js';
import type { HyperlinkEditData } from './hyperlink-edit-data.js';
import type { BuildingBlockAvailability, BuildingBlockRequest, BuildingBlockRequests } from './requests.js';
/** The deck, slide and slide position an asynchronous insert must still target when it lands. */
export interface BuildingBlockTarget {
    /** The loaded deck's identity (the binding's handler); null before a deck loads. */
    deck: unknown;
    slideId: string | undefined;
    slideIndex: number;
}
/** What a binding supplies; every member is read at call time. */
export interface BuildingBlockSessionPort {
    /** The binding's state as `describeBuildingBlockActions` reads it; the session derives the rest. */
    availabilityInput(): BuildingBlockAvailabilityInput;
    fileLimits(): HostFileLimits | undefined;
    onRequest?(request: BuildingBlockRequest): void;
    target(): BuildingBlockTarget;
    canvasSize(): CanvasSize;
    /** The first of the effective selection, as the insert handlers read it. */
    selectedElement(): PptxElement | null;
    slideCount(): number;
    activeSlide(): PptxSlide | undefined;
    /** The layouts the active slide may switch to (its master's). */
    scopedLayouts(): PptxLayoutOption[];
    /** History-tracked insertion of a prepared element on the active slide. */
    addElement(element: PptxElement): void;
    /** Insert an audio or video file; `sameTarget` is checked before the element is added. */
    insertMediaFile(file: File, sameTarget: () => boolean): Promise<BuildingBlockResult>;
    /** Apply a validated link to the selection (refuses unsafe URLs itself). */
    applyHyperlink(data: HyperlinkEditData): BuildingBlockResult;
    removeHyperlink(): BuildingBlockResult;
    insertSmartArt(layout: SmartArtLayout, items: string[]): void;
    insertChart(kind: InsertChartKind, options?: InsertChartOptions): void;
    insertEquation(omml: Record<string, unknown>): void;
    updateEquation(omml: Record<string, unknown>): void;
    findReplace(): BuildingBlockFindReplacePort;
    /** Apply a layout to the active slide; rejects when the layout cannot be applied. */
    applyLayout(path: string): Promise<void>;
    /** Decode a picked image; defaults to `createImageElementFromFile`. */
    decodeImage?(file: File, canvasSize: CanvasSize): Promise<PptxElement | null>;
    /** `actions.cancel()` ran: close what the binding mirrors (the shortcut help). */
    onCancel?(): void;
}
/** Every availability entry for a binding's state: the core workflows and the slide show dialogs. */
export declare function describeBuildingBlockAvailability(input: BuildingBlockAvailabilityInput): BuildingBlockAvailability;
/** The OMML of the element's first equation run, null when it has none. */
export declare function selectionEquation(element: PptxElement | null): Record<string, unknown> | null;
export interface PptxBuildingBlockSession {
    /** The pending request as a controller (adapt it with the binding's store adapter). */
    readonly requests: BuildingBlockRequests;
    /** Context handed to registered groups. */
    readonly context: BuildingBlockGroupContext;
    /** The current `actions` object; call it from the binding's reactive scope. */
    actions(): ViewerBuildingBlockActions;
    /** Raise a request (what the toolbar's Picture and Video controls do). */
    request(next: BuildingBlockRequest): boolean;
    /** Home > Layout (any path the handler accepts) and Reset, as the toolbar runs them. */
    applyLayout(path: string): Promise<BuildingBlockResult>;
    resetSlide(): Promise<BuildingBlockResult>;
    /** Mirror a toggle the host shows (the shortcut help opening or closing); see `announce`. */
    announce(next: BuildingBlockRequest, open: boolean): void;
    /** Add a group's operations under its `actions` key. Returns the unregister function. */
    register<K extends BuildingBlockActionGroupId, Port>(group: BuildingBlockActionGroup<K, Port>, port: Port): () => void;
}
export declare function createPptxBuildingBlockSession(port: BuildingBlockSessionPort): PptxBuildingBlockSession;
//# sourceMappingURL=session.d.ts.map