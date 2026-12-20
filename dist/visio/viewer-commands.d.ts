import type { VisioGridSteps } from 'ooxml-core/visio/ui';
import type { ViewerController, ViewerState } from './controller.js';
import type { ViewerZoomGesture } from './viewer-zoom-gesture.js';
import { type VisioRibbonAction, type CanvasTool } from './ribbon-action.js';
import type { Rulers } from './viewer-ruler.js';
import { type ClipboardOperation } from './viewer-clipboard.js';
import { ViewerLayoutCommands } from './viewer-layout-commands.js';
export type { CanvasTool } from './ribbon-action.js';
interface CommandHost {
    locale?(): string;
    macros?(): void;
    /** True when a host capability refuses the action (`customization.capabilities`). */
    blocked?(action: VisioRibbonAction): boolean;
    /** True when the host's customisation hides a command id (`customization.capabilities`). */
    commandHidden?(id: string): boolean;
    root: ShadowRoot;
    viewport: HTMLElement;
    rulers: Rulers;
    controller: ViewerController;
    /** Ctrl+wheel zoom previews through the canvas's interactive zoom. */
    zoom: ViewerZoomGesture;
    fit(mode: 'page' | 'width'): void;
    togglePane(pane: 'shapes' | 'inspector'): void;
    reveal(panel: 'edit' | 'notes' | 'selection' | 'format', focusText: boolean): void;
    focusSearch(): void;
    focusReplace?(): void;
    togglePanZoom(): void;
    /** Visio's Presentation Mode (F5). */
    present?(): void;
    /** True while Presentation Mode owns the screen. */
    presenting?(): boolean;
    toggleSizePosition(): void;
    /** Transient command feedback for the status bar; document text is never interpreted as markup. */
    announce(message: string): void;
    toolChanged?(): void;
}
/**
 * Visio command state (tool, grid, pending edits) and keyboard shortcuts. Ribbon controls emit
 * typed `ribbon-action` events and shortcuts build the same actions; both go through
 * `routeRibbonAction`. Document mutation stays in the controller and core.
 */
export declare class ViewerCommands {
    #private;
    private readonly host;
    set showExternalDataAfterImport(value: boolean);
    readonly layoutCommands: ViewerLayoutCommands;
    constructor(host: CommandHost);
    /** Page grid spacing; Snap & Glue controls snapping independently of View > Grid. */
    get gridStep(): VisioGridSteps | 0;
    get tool(): CanvasTool;
    /** Browser clipboard transport used by the element's public clipboard methods. */
    clipboard(operation: ClipboardOperation): Promise<void>;
    /** Run one typed action, exactly as a ribbon control or shortcut would. */
    run(action: VisioRibbonAction): void;
    wire(): () => void;
    setTool(tool: CanvasTool): void;
    /**
     * The ribbon built a tab on first show: a control found earlier may no longer be the first
     * match for its id, so the controls are looked up again on the next render.
     */
    ribbonBuilt(): void;
    render(state: ViewerState): void;
}
