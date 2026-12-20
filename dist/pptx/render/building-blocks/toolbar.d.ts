/**
 * The compact building-blocks toolbar every port without a full ribbon component renders
 * (vanilla's `mountToolbar`, and the Vue, Svelte and Angular `Toolbar` blocks): which controls it
 * has, their order, labels (existing dictionary keys) and enabled / pressed state. The binding
 * only maps each control onto a button and calls {@link runBuildingBlockToolbarControl}.
 *
 * React keeps its full ribbon `Toolbar` (`toolbarProps`); this is the common subset the other
 * ports share. DOM-free and framework-free.
 *
 * @module render/building-blocks/toolbar
 */
import type { BuildingBlockActionId, BuildingBlockActionState } from '../building-block-actions.js';
import type { ToolbarActionId } from '../toolbar-actions.js';
import type { PptxBuildingBlockSession } from './session.js';
export type BuildingBlockToolbarGroupId = 'history' | 'insert' | 'editing' | 'view' | 'navigation';
export type BuildingBlockToolbarControlId = 'undo' | 'redo' | 'insertImage' | 'insertMedia' | 'insertChart' | 'insertSmartArt' | 'insertEquation' | 'hyperlink' | 'find' | 'resetLayout' | 'zoomOut' | 'zoomIn' | 'zoomToFit' | 'previousSlide' | 'nextSlide';
export interface BuildingBlockToolbarControl {
    id: BuildingBlockToolbarControlId;
    /** A `pptx.*` dictionary key; translate it with the binding's translator. */
    labelKey: string;
    disabled: boolean;
    /** Set for toggles (the find bar). */
    pressed?: boolean;
}
export interface BuildingBlockToolbarGroup {
    id: BuildingBlockToolbarGroupId;
    controls: BuildingBlockToolbarControl[];
}
export interface BuildingBlockToolbarInput {
    availability: Record<BuildingBlockActionId, BuildingBlockActionState>;
    canUndo: boolean;
    canRedo: boolean;
    findOpen: boolean;
    slideIndex: number;
    slideCount: number;
    /** The host's `hiddenActions`: `undo`, `redo`, `insert`, `zoom` and `navigation` apply here. */
    hiddenActions?: readonly ToolbarActionId[] | undefined;
}
export declare function describeBuildingBlockToolbar(input: BuildingBlockToolbarInput): BuildingBlockToolbarGroup[];
/** The binding's view operations a toolbar control may run (its own history, zoom and slides). */
export interface BuildingBlockToolbarView {
    undo(): void;
    redo(): void;
    toggleFind(): void;
    zoomOut(): void;
    zoomIn(): void;
    zoomToFit(): void;
    previousSlide(): void;
    nextSlide(): void;
}
/**
 * Run a toolbar control: insert controls raise the host request (the building blocks mount no
 * picker or dialog), Reset runs the session's layout reset, the rest are view operations.
 */
export declare function runBuildingBlockToolbarControl(id: BuildingBlockToolbarControlId, session: Pick<PptxBuildingBlockSession, 'request' | 'resetSlide'>, view: BuildingBlockToolbarView): void;
//# sourceMappingURL=toolbar.d.ts.map