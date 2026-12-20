import type { ViewerController } from './controller.js';
import type { VisioRibbonAction, CanvasTool, VisioFormattingAction, VisioPictureAction, VisioInsertItem, VisioDataCommand, VisioLayoutAction, VisioTextFeature } from './ribbon-action.js';
/** The controllers a ribbon action can reach. The element supplies each one. */
export interface RibbonTargets {
    controller: ViewerController;
    history(key: 'undo' | 'redo'): void;
    deleteSelection(): void;
    duplicateSelection(): void;
    groupSelection(operation: 'group' | 'ungroup'): void;
    clipboard(action: Extract<VisioRibbonAction, {
        type: 'clipboard';
    }>): void;
    rotateSelection(direction: 'left' | 'right'): void;
    flipSelection(axis: 'horizontal' | 'vertical'): void;
    changeShape(shape: Extract<VisioRibbonAction, {
        type: 'change-shape';
    }>['shape']): void;
    insertDiagramPart(action: Extract<VisioRibbonAction, {
        type: 'diagram-part';
    }>): void;
    swimlane(action: Extract<VisioRibbonAction, {
        type: 'swimlane';
    }>): void;
    orgChart(action: Extract<VisioRibbonAction, {
        type: 'org-chart';
    }>): void;
    formatSelection(action: VisioFormattingAction): void;
    formatPainter(mode: 'once' | 'sticky' | 'cancel'): void;
    arrangeSelection(action: Extract<VisioRibbonAction, {
        type: 'arrange';
    }>): void;
    setTool(tool: CanvasTool): void;
    cancelDrawing(): void;
    openAddIns(mode: Extract<VisioRibbonAction, {
        type: 'office-add-ins';
    }>['mode']): void;
    insertPage(): void;
    managePage(command: Extract<VisioRibbonAction, {
        type: 'page-manage';
    }>['command']): void;
    insert(item: VisioInsertItem): void;
    data(command: VisioDataCommand): void;
    textFeature(feature: VisioTextFeature): void;
    /** Opens the Format Shape task pane, at a section when given. */
    showFormatPane(section?: 'fill' | 'line' | 'effects'): void;
    pageTheme(action: Extract<VisioRibbonAction, {
        type: 'page-theme';
    }>): void;
    toggleGrid(): void;
    toggleConnectionPoints?(): void;
    connectorRoute?(action: Extract<VisioRibbonAction, {
        type: 'connector-route';
    }>): void;
    toggleRuler(): void;
    togglePanZoom(): void;
    toggleSizePosition(): void;
    toggleFullscreen(): void;
    present(): void;
    togglePane(pane: 'shapes' | 'inspector'): void;
    /** F6 and Shift+F6: move the keyboard to the next or previous region of the window. */
    moveRegion(direction: 1 | -1): void;
    reveal(panel: 'edit' | 'notes' | 'selection' | 'format', focusText: boolean): void;
    fit(mode: 'page' | 'width'): void;
    focusSearch(): void;
    focusReplace(): void;
    pageSetup(command: Extract<VisioRibbonAction, {
        type: 'page-setup';
    }>['command']): void;
    review(action: Extract<VisioRibbonAction, {
        type: 'review';
    }>): void;
    /** Layout, layers, selection, guides, explorer, export and help (ViewerLayoutCommands). */
    layout(action: VisioLayoutAction): void;
    /** Container Format: fit, select the contents or disband the selected container. */
    container(command: Extract<VisioRibbonAction, {
        type: 'container';
    }>['command']): void;
    /** Container Format > Margins, Automatic Resize and Lock Container. */
    containerOptions(action: Extract<VisioRibbonAction, {
        type: 'container-options';
    }>): void;
    /** Picture Format > Brightness, Contrast and Crop of the selected picture. */
    picture(action: VisioPictureAction): void;
}
/** Routes a ribbon, status-bar or shortcut action to the controller that owns it. */
export declare function routeRibbonAction(targets: RibbonTargets, action: VisioRibbonAction): void;
