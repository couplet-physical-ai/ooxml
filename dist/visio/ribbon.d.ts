import { buildHomePanel } from './ribbon-home.js';
import { buildDataPanel, buildDesignPanel, buildHelpPanel, buildInsertPanel, buildProcessPanel, buildReviewPanel } from './ribbon-other-tabs.js';
import { buildShapeFormatPanel } from './ribbon-shape-format.js';
import { buildChartDesignPanel, buildContainerFormatPanel, buildPictureFormatPanel } from './ribbon-contextual-formats.js';
import { buildOrgChartPanel } from './ribbon-org-chart.js';
import { buildSwimlanePanel } from './ribbon-swimlane.js';
import { buildViewPanel } from './ribbon-view.js';
export type { VisioRibbonAction } from './ribbon-action.js';
/** Visio's ribbon tab order. File (backstage) belongs to the host application. */
export declare const RIBBON_TABS: readonly [readonly ['home', 'Home', typeof buildHomePanel], readonly ['insert', 'Insert', typeof buildInsertPanel], readonly ['design', 'Design', typeof buildDesignPanel], readonly ['data', 'Data', typeof buildDataPanel], readonly ['process', 'Process', typeof buildProcessPanel], readonly ['review', 'Review', typeof buildReviewPanel], readonly ['view', 'View', typeof buildViewPanel], readonly ['help', 'Help', typeof buildHelpPanel], readonly ['shape-format', 'Shape Format', typeof buildShapeFormatPanel], readonly ['picture-format', 'Picture Format', typeof buildPictureFormatPanel], readonly ['container-format', 'Container Format', typeof buildContainerFormatPanel], readonly ['chart-design', 'Chart Design', typeof buildChartDesignPanel], readonly ['cross-functional', 'Cross-Functional Flowchart', typeof buildSwimlanePanel], readonly ['org-chart', 'Org Chart', typeof buildOrgChartPanel]];
export type RibbonTab = (typeof RIBBON_TABS)[number][0];
/**
 * Dispatched (bubbling) from the ribbon after panels got their commands, with the new panels in
 * `detail.panels`. The viewer answers by preparing them as it prepared the ribbon (KeyTips,
 * language, capabilities) and rendering its state into them.
 */
export declare const RIBBON_PANELS_BUILT = "visio-ribbon-panels-built";
export type RibbonPanelsBuiltEvent = CustomEvent<{
    panels: readonly HTMLElement[];
}>;
/** True while `panel` is a shell whose commands are built the first time it shows. */
export declare function ribbonPanelPending(panel: Element): boolean;
/** Builds the commands of tab `tab` now, if they are not built yet. */
export declare function buildRibbonPanel(ribbon: HTMLElement, tab: string): void;
/**
 * Builds every panel still waiting, for what needs the whole command set at once: Tell me lists
 * every command, with the state the viewer gives it.
 */
export declare function buildRibbonPanels(ribbon: HTMLElement): void;
/**
 * Builds a panel whenever the shared ribbon unhides it other than by a picked tab (a tab chosen in
 * code, the next tab taking over from a hidden one, the peek of a collapsed ribbon), until the
 * returned function is called. A tab chosen while nothing watched is built at once.
 */
export declare function watchRibbonPanels(ribbon: HTMLElement): () => void;
/**
 * The Visio ribbon on the shared `office-ui-ribbon`: File, one panel per tab and Tell me (the
 * Quick Access Toolbar is in the title bar, `title-bar.ts`). The shared element owns the tab row, selection and arrow-key movement;
 * commands emit `ribbon-action` events for the router.
 *
 * Home's commands are built at once; every other panel starts as an empty shell (the shared
 * ribbon draws the tab row from the panels' labels) and gets its commands the first time it
 * shows, so opening a drawing does not build the eight tabs and six contextual tabs nobody has
 * looked at yet.
 */
export declare function createRibbon(doc: Document): HTMLElement;
