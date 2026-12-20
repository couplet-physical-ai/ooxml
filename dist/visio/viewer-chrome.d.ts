import type { ViewerController, ViewerState } from './controller.js';
/**
 * Static workspace markup (legacy; migrate to builders when next changed). The ribbon, Shapes
 * window, page tabs and status bar are built by their own modules. Visio keeps pages in the
 * bottom tabs and the All pages list, so there is no page pane. The right task pane shows one
 * view at a time (Shape Data, or Format Shape, which builds its own view), and starts closed.
 */
export declare const viewerChromeTemplate = "<div class=\"workspace\">\n  <div class=\"viewport\" tabindex=\"0\" role=\"region\" aria-label=\"Diagram canvas\"></div>\n  <office-ui-task-pane id=\"inspector-pane\" class=\"inspector-pane\" label=\"Shape Data\" hidden>\n    <section class=\"shape-inspector\" data-pane-view=\"selection\"><p class=\"selection-hint\">No Shape Data</p><div></div></section>\n  </office-ui-task-pane>\n</div>";
/** The titles Visio gives the task pane views. */
declare const PANE_TITLES: {
    readonly selection: 'Shape Data';
    readonly format: 'Format Shape';
};
export type PaneView = keyof typeof PANE_TITLES;
export type TaskPane = 'shapes' | 'inspector';
/** Presentation state stays local; page navigation uses the same controller as every binding. */
export declare class ViewerChrome {
    #private;
    constructor(root: ShadowRoot, controller: ViewerController);
    wire(): () => void;
    showTab(tab: string): void;
    /** Close the popup of a folded ribbon group (a command ran or the tab changed). */
    closeRibbonPopups(): void;
    /** Show or hide a task pane; compact layouts close a folded group's popup afterwards. */
    togglePane(pane: TaskPane): void;
    /** Check the task pane commands of the panes that show (a ribbon tab was just built). */
    syncRibbon(): void;
    /** Show a task pane view (Shape Data, Format Shape) and move focus into it. */
    reveal(kind: PaneView): void;
    render(state: ViewerState): void;
}
export {};
