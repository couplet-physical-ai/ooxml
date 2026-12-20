/**
 * Toolbar action / ribbon-tab visibility: a single, framework-agnostic
 * catalogue of every top-level toolbar button and ribbon tab a host app can
 * independently hide. Each binding exposes a `hiddenActions?: ToolbarActionId[]`
 * prop, threads it down to the relevant render sites, and gates them with
 * `isActionHidden`. Default (`undefined` / `[]`) hides nothing, matching
 * today's always-visible behaviour.
 *
 * `TOOLBAR_TABS` is also the canonical ribbon-tab list/order, replacing the
 * copy hand-duplicated in each binding (React's `TOOLBAR_SECTIONS`, Vue's
 * `ribbon-constants.ts`, Angular's `RIBBON_TABS`, etc.) so the tab set can't
 * drift between bindings. Per-tab icons stay in each binding (icon libraries
 * differ per framework); only id + i18n key + order are shared here.
 */
/**
 * A single toolbar button/control that can be hidden independently of the
 * ribbon tab it may also appear inside. `zoom` and `navigation` each cover a
 * whole control cluster (zoom in/out/fit, prev/next) rather than each button
 * in it, matching how hosts actually want to hide/keep them as a unit.
 */
export type ToolbarButtonId = 'share' | 'broadcast' | 'export' | 'undo' | 'redo' | 'record' | 'notes' | 'fullscreen' | 'zoom' | 'navigation' | 'mergeShapes' | 'crop';
/** A top-level ribbon tab. `record` intentionally shares its id with the quick-access Record button above: both surface the same recording feature, so hiding one hides the other. */
export type ToolbarTabId = 'file' | 'home' | 'insert' | 'draw' | 'design' | 'transitions' | 'animations' | 'slideShow' | 'record' | 'review' | 'view' | 'help';
export type ToolbarActionId = ToolbarButtonId | ToolbarTabId;
/**
 * PowerPoint's contextual tabs: they join the tab row only while the
 * selection is of their kind (see `contextualTabsForElement` in
 * `ribbon-galleries/`). Kept apart from `ToolbarTabId` because they are not
 * part of the fixed tab order every binding renders.
 */
export type RibbonContextualTabId = 'shapeFormat' | 'pictureFormat' | 'tableDesign' | 'tableLayout' | 'chartDesign' | 'chartFormat' | 'smartArtDesign' | 'videoFormat' | 'audioFormat' | 'playback' | 'smartArtFormat';
export interface RibbonContextualTabDefinition {
    id: RibbonContextualTabId;
    labelKey: string;
}
/** The contextual tabs, in the order PowerPoint appends them. */
export declare const RIBBON_CONTEXTUAL_TABS: readonly RibbonContextualTabDefinition[];
export interface ToolbarTabDefinition {
    id: ToolbarTabId;
    labelKey: string;
}
export declare const TOOLBAR_TABS: ToolbarTabDefinition[];
/** True when `id` is present in the host's `hiddenActions` list. */
export declare function isActionHidden(id: ToolbarActionId, hiddenActions: readonly ToolbarActionId[] | undefined): boolean;
/** Filters a ribbon-tab list down to the ones the host hasn't hidden. */
export declare function filterVisibleTabs<T extends {
    id: ToolbarTabId;
}>(tabs: readonly T[], hiddenActions: readonly ToolbarActionId[] | undefined): T[];
//# sourceMappingURL=toolbar-actions.d.ts.map