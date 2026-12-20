/**
 * The per-viewer customisation store plus the imperative helper API every
 * binding exposes on its component ref / instance.
 *
 * A binding creates ONE controller per viewer, feeds its `customization`
 * prop into `setCustomization`, subscribes to it (React through
 * `useSyncExternalStore`, Vue through a `shallowRef`, Angular through a
 * signal, Svelte through `$state`, Vanilla by calling it), and spreads
 * `controller.api` onto its public handle. Because the helpers live here, the
 * five handles expose the same methods with the same semantics.
 *
 * @module render/customization/customization-controller
 */
import type { BackstagePage } from '../backstage.js';
import type { BackstageCardId } from '../backstage-cards.js';
import type { CanvasContextMenuCommandId } from '../canvas-context-menu-commands.js';
import type { ContextMenuCommandId } from '../context-menu-commands.js';
import type { EditorKeyActionName } from '../editor-keymap.js';
import type { GoogleFontsOption } from '../google-webfonts.js';
import type { ViewerOptionPrimitive } from '../options/viewer-options.js';
import type { RibbonContextualTabId, ToolbarButtonId, ToolbarTabId } from '../toolbar-actions.js';
import type { ResolvedCustomization } from './customization-resolve.js';
import type { HostBackstagePage, ViewerRegionId, ViewerRegionRenderer } from './customization-regions.js';
import type { OptionsPageId, OptionsSectionId, OptionsSettingId, ShortcutChord, ViewerCapabilityId, ViewerCustomization, ViewerDialogId, ViewerFeatureId, ViewerPanelId } from './customization-types.js';
import type { RibbonControlId, RibbonGroupId } from './ribbon-control-ids.js';
/** The imperative methods every binding's component handle exposes. */
export interface ViewerCustomizationApi {
    /** The current customisation object (a snapshot; do not mutate). */
    getCustomization(): ViewerCustomization;
    /** Replace the whole customisation. */
    setCustomization(next: ViewerCustomization): void;
    /** Merge a partial customisation (see `mergeCustomization`). */
    updateCustomization(patch: ViewerCustomization): void;
    /** Drop every customisation, back to the stock UI. */
    resetCustomization(): void;
    /** Hide a fixed tab, or stop a contextual tab (`shapeFormat`, ...) from appearing. */
    hideRibbonTab(tab: ToolbarTabId | RibbonContextualTabId): void;
    showRibbonTab(tab: ToolbarTabId | RibbonContextualTabId): void;
    /** Hide a group inside a tab (`home.font`). */
    hideRibbonGroup(group: RibbonGroupId): void;
    showRibbonGroup(group: RibbonGroupId): void;
    /** Hide a top-level toolbar button or any ribbon control (`home.font.bold`). */
    hideToolbarButton(button: ToolbarButtonId | RibbonControlId): void;
    showToolbarButton(button: ToolbarButtonId | RibbonControlId): void;
    /** Alias of `hideToolbarButton` for a ribbon control id. */
    hideRibbonControl(control: RibbonControlId): void;
    showRibbonControl(control: RibbonControlId): void;
    hideOptionsPage(page: OptionsPageId): void;
    showOptionsPage(page: OptionsPageId): void;
    hideOptionsSection(section: OptionsSectionId): void;
    showOptionsSection(section: OptionsSectionId): void;
    hideSetting(setting: OptionsSettingId): void;
    showSetting(setting: OptionsSettingId): void;
    /** Pin a setting to `value`; `hidden` also removes it from the dialog. */
    lockSetting(setting: OptionsSettingId, value: ViewerOptionPrimitive, hidden?: boolean): void;
    unlockSetting(setting: OptionsSettingId): void;
    /** Set (or with `undefined`, clear) the host default for a setting. */
    setSettingDefault(setting: OptionsSettingId, value: ViewerOptionPrimitive | undefined): void;
    hideBackstagePage(page: BackstagePage): void;
    showBackstagePage(page: BackstagePage): void;
    hideBackstageCard(card: BackstageCardId): void;
    showBackstageCard(card: BackstageCardId): void;
    hideContextMenuCommand(command: ContextMenuCommandId): void;
    showContextMenuCommand(command: ContextMenuCommandId): void;
    hideCanvasContextMenuCommand(command: CanvasContextMenuCommandId): void;
    showCanvasContextMenuCommand(command: CanvasContextMenuCommandId): void;
    disableShortcut(action: EditorKeyActionName): void;
    enableShortcut(action: EditorKeyActionName): void;
    /** Move a command onto new chord(s); `undefined` restores the built-in chord. */
    remapShortcut(action: EditorKeyActionName, chords: ShortcutChord | readonly ShortcutChord[] | undefined): void;
    setPanelVisible(panel: ViewerPanelId, visible: boolean): void;
    setFeatureEnabled(feature: ViewerFeatureId, enabled: boolean): void;
    setDialogAvailable(dialog: ViewerDialogId, available: boolean): void;
    /** Turn one capability on or off (`undefined` returns it to the default). */
    setCapability(capability: ViewerCapabilityId, allowed: boolean | undefined): void;
    /** Replace a region with host UI, or with `undefined` restore the built-in. */
    setRegion(region: ViewerRegionId, renderer: ViewerRegionRenderer | undefined): void;
    /** Add a File tab page, or replace the host page with the same id. */
    addBackstagePage(page: HostBackstagePage): void;
    removeBackstagePage(id: string): void;
}
export interface ViewerCustomizationController {
    /** The helper methods, ready to spread onto a component handle. */
    readonly api: ViewerCustomizationApi;
    /** The normalised view the render sites read. Stable until the next change. */
    getResolved(): ResolvedCustomization;
    /** Subscribe to every change; returns the unsubscribe function. */
    subscribe(listener: () => void): () => void;
    /**
     * Apply the host `allowExternalContent` switch: a boolean locks the Trust
     * Center setting `trust.allowExternalContent` to it, `undefined` leaves the
     * setting to the user (and to `customization.options.locked`). Kept beside
     * the customisation, so `setCustomization` and `resetCustomization` never
     * drop it.
     */
    setAllowExternalContent(allow: boolean | undefined): void;
    /**
     * Apply the host `googleFonts` value: `false` (or an invalid mirror URL)
     * locks the Trust Center setting `trust.allowFontDownloads` off, a valid
     * `{ baseUrl }` locks it on, `undefined` leaves it to the user. Kept
     * beside the customisation like {@link setAllowExternalContent}.
     */
    setGoogleFonts(host: GoogleFontsOption | undefined): void;
}
/** Create the store for one viewer instance, seeded with `initial`. */
export declare function createCustomizationController(initial?: ViewerCustomization): ViewerCustomizationController;
//# sourceMappingURL=customization-controller.d.ts.map