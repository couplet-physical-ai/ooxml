/**
 * Normalise a `ViewerCustomization` into the sets every decision function
 * reads, folding the cross-cutting rules in ONCE so no binding re-derives them:
 *
 *  - switching off the `ai` feature removes the AI context-menu entries and the
 *    AI Options page;
 *  - switching off `collaboration` removes the Share and Broadcast dialogs;
 *  - switching off `comments` removes the Add Comment menu entry;
 *  - switching off `presentMode` removes the Slide Show tab;
 *  - switching off `editPoints` removes the Edit Points menu entry;
 *  - hiding a dialog removes every entry point that opens it (toolbar button,
 *    File tab page, action card);
 *  - hiding every export format removes the Export page and button;
 *  - `capabilities` expand into the dialogs, features and commands they gate,
 *    and hiding a dialog or panel removes the buttons, menu entries and
 *    shortcuts that open it (the tables are in `customization-entry-points.ts`).
 *
 * @module render/customization/customization-resolve
 */
import type { BackstagePage } from '../backstage.js';
import type { BackstageCardId } from '../backstage-cards.js';
import type { CanvasContextMenuCommandId } from '../canvas-context-menu-commands.js';
import type { ContextMenuCommandId } from '../context-menu-commands.js';
import type { EditPointsCommandId } from '../edit-points/edit-points-menu.js';
import type { RibbonContextualTabId, ToolbarActionId } from '../toolbar-actions.js';
import type { ResolvedKeyboardCustomization } from './customization-keymap.js';
import type { HostBackstagePage, ViewerRegionId, ViewerRegionRenderer } from './customization-regions.js';
import type { ViewerCapabilities, OptionsPageId, OptionsSectionId, OptionsSettingId, OptionsSettingValues, ViewerCustomization, ViewerDialogId, ViewerDrawingToolId, ViewerFeatureId, ViewerPanelId } from './customization-types.js';
import type { RibbonControlId, RibbonGroupId } from './ribbon-control-ids.js';
/** The normalised, set-based view of a customisation. Treat as immutable. */
export interface ResolvedCustomization {
    hiddenInspectorCards: ReadonlySet<import('./inspector-customization.js').InspectorCardId>;
    /** Format pane sections the host hides (`inspector.hiddenSections`). */
    hiddenFormatSections: ReadonlySet<import('../inspector/format-sections.js').FormatSectionId>;
    /** Format pane sections moved to the front, in order (`inspector.sectionOrder`). */
    formatSectionOrder: readonly import('../inspector/format-sections.js').FormatSectionId[];
    hiddenActions: ReadonlySet<ToolbarActionId>;
    /** Contextual tabs (`shapeFormat`, ...) the host never wants shown. */
    hiddenContextualTabs: ReadonlySet<RibbonContextualTabId>;
    /** Catalogued ribbon groups to hide (`ribbon.hiddenGroups`). */
    hiddenRibbonGroups: ReadonlySet<RibbonGroupId>;
    /** Catalogued ribbon controls to hide (the `<tab>.<group>.<control>` part of `ribbon.hiddenButtons`). */
    hiddenRibbonControls: ReadonlySet<RibbonControlId>;
    hiddenOptionsPages: ReadonlySet<OptionsPageId>;
    hiddenOptionsSections: ReadonlySet<OptionsSectionId>;
    hiddenSettings: ReadonlySet<OptionsSettingId>;
    lockedSettings: OptionsSettingValues;
    defaultSettings: OptionsSettingValues;
    hiddenBackstagePages: ReadonlySet<BackstagePage>;
    hiddenBackstageCards: ReadonlySet<BackstageCardId>;
    hiddenElementCommands: ReadonlySet<ContextMenuCommandId>;
    extraElementCommands: NonNullable<ViewerCustomization['contextMenu']>['extraElementCommands'];
    extraCanvasCommands: NonNullable<ViewerCustomization['contextMenu']>['extraCanvasCommands'];
    hiddenCanvasCommands: ReadonlySet<CanvasContextMenuCommandId>;
    hiddenEditPointsCommands: ReadonlySet<EditPointsCommandId>;
    hiddenDrawingTools: ReadonlySet<ViewerDrawingToolId>;
    elementMenuEnabled: boolean;
    canvasMenuEnabled: boolean;
    hiddenPanels: ReadonlySet<ViewerPanelId>;
    disabledFeatures: ReadonlySet<ViewerFeatureId>;
    hiddenDialogs: ReadonlySet<ViewerDialogId>;
    keyboard: ResolvedKeyboardCustomization;
    /** The host's capability switches as given (`edit` is read by `isEditingAllowed`). */
    capabilities: ViewerCapabilities;
    /** Replaced regions; a hidden region is left out even when the host replaced it. */
    regions: ReadonlyMap<ViewerRegionId, ViewerRegionRenderer>;
    /** Host File tab pages, in the order given. */
    hostBackstagePages: readonly HostBackstagePage[];
}
/** Normalise `customization` (undefined means "customise nothing"). */
export declare function resolveCustomization(customization: ViewerCustomization | undefined): ResolvedCustomization;
/** The resolution of "no customisation", shared so it is allocated once. */
export declare const EMPTY_RESOLVED_CUSTOMIZATION: ResolvedCustomization;
/**
 * The `hiddenActions` list a binding threads through its existing ribbon and
 * toolbar gates: the legacy `hiddenActions` prop unioned with the ribbon,
 * dialog and feature rules above. Returns `undefined` when nothing is hidden,
 * which is what those gates treat as "show everything".
 */
export declare function resolveEffectiveHiddenActions(resolved: ResolvedCustomization, legacyHiddenActions?: readonly ToolbarActionId[]): ToolbarActionId[] | undefined;
/**
 * True unless the host made the deck read-only (`capabilities.edit: false`).
 * A binding's effective edit state is its own edit prop AND this.
 */
export declare function isEditingAllowed(resolved: ResolvedCustomization): boolean;
/**
 * True unless the host switched copying off (`capabilities.copy: false`): every
 * command that copies slides or their content out of the deck is then absent
 * or disabled (Copy Slide as Image, the Slide Sorter's Copy and its system
 * clipboard copy, Copy and Cut).
 */
export declare function isCopyAllowed(resolved: ResolvedCustomization): boolean;
/** The host renderer replacing `region`, or undefined to render the built-in. */
export declare function getRegionRenderer(resolved: ResolvedCustomization, region: ViewerRegionId): ViewerRegionRenderer | undefined;
/** True when the host replaced `region` (and did not also hide it). */
export declare function isRegionReplaced(resolved: ResolvedCustomization, region: ViewerRegionId): boolean;
/** True unless the host removed this chrome region. */
export declare function isPanelVisible(resolved: ResolvedCustomization, panel: ViewerPanelId): boolean;
/** True unless the host switched this feature area off. */
export declare function isFeatureEnabled(resolved: ResolvedCustomization, feature: ViewerFeatureId): boolean;
/** True unless the host removed this dialog (directly, or via a feature). */
export declare function isDialogAvailable(resolved: ResolvedCustomization, dialog: ViewerDialogId): boolean;
/**
 * True unless the host switched Edit Points off (the feature, or just its
 * element context-menu entry, which is its only entry point).
 */
export declare function isEditPointsEnabled(resolved: ResolvedCustomization): boolean;
/** True unless the host removed this Insert > Shapes drawing tool. */
export declare function isDrawingToolVisible(resolved: ResolvedCustomization, tool: ViewerDrawingToolId): boolean;
//# sourceMappingURL=customization-resolve.d.ts.map