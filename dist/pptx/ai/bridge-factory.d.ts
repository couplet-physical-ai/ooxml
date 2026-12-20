/**
 * `createPptxAiBridge`: the one {@link PptxAiBridge} implementation.
 *
 * Every binding used to carry its own 200 to 250 line copy of the same bridge
 * (deck metadata, the slide write choke points, the whole-deck read and the
 * field-by-field `applyDeckData` fan-out), and the copies had begun to drift
 * (titles, clearing document properties, which binding reported core property
 * changes to the host). The logic lives here now; a binding supplies a
 * {@link PptxAiBridgePort}: live getters and the setters that route each write
 * through its own undo history.
 *
 * This module has no dependency on the optional `ai` SDK, so a binding can
 * build the bridge eagerly and only load the SDK when the panel opens.
 *
 * @module ai/bridge-factory
 */
import type { ParsedTableStyleMap, PptxAppProperties, PptxCoreProperties, PptxCustomProperty, PptxCustomShow, PptxHandler, PptxPresentationProperties, PptxSection, PptxSlide, PptxTagCollection, PptxTheme, PptxViewProperties } from 'ooxml-core/pptx';
import type { PptxAiBridge, PptxAiFocusedTarget, PptxAiNotifyLevel } from './bridge.js';
/** Canvas size in CSS pixels. */
export interface PptxAiCanvasSize {
    width: number;
    height: number;
}
/** What a binding supplies so {@link createPptxAiBridge} can drive its editor. */
export interface PptxAiBridgePort {
    getSlides(): readonly PptxSlide[];
    getActiveSlideIndex(): number;
    getCanvasSize(): PptxAiCanvasSize;
    getTheme(): PptxTheme | undefined;
    getHandler(): PptxHandler | null | undefined;
    /** See {@link PptxAiBridge.getDeckLoad}: changes on every presentation load, and only then. */
    getDeckLoad(): number;
    /** Display name of the document, used as the deck title when present. */
    getFileName?(): string | undefined;
    getSections(): readonly PptxSection[] | undefined;
    /** Custom shows (`p:custShowLst`). Optional: without it manage_custom_shows cannot change the deck. */
    getCustomShows?(): readonly PptxCustomShow[] | undefined;
    getPresentationProperties(): PptxPresentationProperties | undefined;
    getCustomProperties(): readonly PptxCustomProperty[] | undefined;
    getCoreProperties(): PptxCoreProperties | undefined;
    getAppProperties(): PptxAppProperties | undefined;
    getViewProperties(): PptxViewProperties | undefined;
    getTableStyleMap(): ParsedTableStyleMap | undefined;
    getTableStylesDefaultId(): string | undefined;
    getTagCollections(): readonly PptxTagCollection[] | undefined;
    goToSlide(index: number): void;
    /** Select elements on a slide; the port navigates first when needed. */
    selectElements(slideIndex: number, elementIds: string[]): void;
    /**
     * Commit a slides edit as ONE undoable history entry. Call `update` with the
     * current slides and commit what it returns; a binding with functional state
     * updates passes it straight through, so two edits in one tick never read
     * stale slides. The bridge clones before an AI updater mutates anything.
     */
    updateSlides(update: (current: readonly PptxSlide[]) => PptxSlide[], label: string): void;
    /** Apply partial theme updates (colour / font scheme) and re-render. */
    applyTheme(updates: Partial<PptxTheme>): void;
    setCanvasSize(size: PptxAiCanvasSize): void;
    setSections(sections: PptxSection[]): void;
    setCustomShows?(shows: PptxCustomShow[]): void;
    setPresentationProperties(properties: PptxPresentationProperties): void;
    /** Core, app and custom document properties, committed as one unit. */
    setDocumentProperties(core: PptxCoreProperties, app: PptxAppProperties, custom: PptxCustomProperty[]): void;
    /** View preferences; not undo-tracked, like the manual View toggles. */
    setViewProperties(properties: PptxViewProperties | undefined): void;
    setTableStyleMap(map: ParsedTableStyleMap): void;
    setTableStylesDefaultId(id: string | undefined): void;
    setTagCollections(tags: PptxTagCollection[]): void;
    /** Called once after `applyDeckData` changed anything (mark the deck dirty). */
    afterDeckUpdate?(): void;
    /** The assistant's focus (picks, pin, live selection); see the panel controller. */
    getFocusedTargets?(): PptxAiFocusedTarget[];
    /** The host's `properties-change`: called when an AI edit changed core properties. */
    onCorePropertiesChanged?(properties: PptxCoreProperties): void;
    /** Host notification sink (status line, toast, console). */
    notify?(message: string, level?: PptxAiNotifyLevel): void;
}
/** First non-empty text on the first slide, the fallback deck title. */
export declare function pptxAiDeckTitle(slides: readonly PptxSlide[]): string | undefined;
/** Build the bridge that exposes a live editor (through `port`) to the AI core. */
export declare function createPptxAiBridge(port: PptxAiBridgePort): PptxAiBridge;
//# sourceMappingURL=bridge-factory.d.ts.map