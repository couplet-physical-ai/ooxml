/**
 * Decision functions that apply a resolved customisation to the descriptor
 * lists the bindings already render: the File > Options schema, the File tab
 * navigation and cards, and the two right-click menus.
 *
 * Each takes the list a binding would have rendered anyway and returns the
 * list it should render instead, so wiring a binding is a one-line change at
 * the render site rather than a new branch per id.
 *
 * @module render/customization/customization-surfaces
 */
import type { HostBackstagePage } from './customization-regions.js';
import type { BackstagePage } from '../backstage.js';
import type { BackstageCard, BackstageCardId } from '../backstage-cards.js';
import type { CanvasContextMenuEntry } from '../canvas-context-menu-commands.js';
import type { ContextMenuEntry } from '../context-menu-commands.js';
import type { ViewerOptionsControl, ViewerOptionsTabDefinition } from '../options/viewer-options-controls.js';
import type { ResolvedCustomization } from './customization-resolve.js';
import type { OptionsPageId, OptionsSettingId } from './customization-types.js';
import type { HostElementMenuContext, HostCanvasMenuContext, CustomizedContextMenuEntry, CustomizedCanvasContextMenuEntry } from './host-menu-commands.js';
/** The `<group>.<key>` id of a schema control. */
export declare function optionsSettingIdOf(control: ViewerOptionsControl): OptionsSettingId;
/** True unless the host hid this Options page. */
export declare function isOptionsPageVisible(resolved: ResolvedCustomization, page: OptionsPageId): boolean;
/** True when the host locked this setting to a fixed value. */
export declare function isSettingLocked(resolved: ResolvedCustomization, id: OptionsSettingId): boolean;
/** True unless the host hid this setting. */
export declare function isSettingVisible(resolved: ResolvedCustomization, id: OptionsSettingId): boolean;
/**
 * The File > Options tabs to render: hidden pages, sections and settings
 * removed, locked settings marked `readOnly`. A page that loses every section
 * (and has no bespoke pane) is removed too. Returns the input unchanged when
 * nothing about Options is customised, so a memoised render stays stable.
 */
export declare function customizeOptionsTabs(tabs: readonly ViewerOptionsTabDefinition[], resolved: ResolvedCustomization): readonly ViewerOptionsTabDefinition[];
/**
 * Drop hidden entries from a menu and repair its separators: a group that
 * lost its first entry hands the rule to its next survivor, and the menu never
 * starts with a rule.
 */
export declare function filterMenuEntries<E extends {
    id: string;
    separatorBefore?: boolean;
}>(entries: readonly E[], hidden: ReadonlySet<string>): E[];
/** The element context menu after the host's customisation (empty when disabled). */
export declare function customizeContextMenuEntries(entries: readonly ContextMenuEntry[], resolved: ResolvedCustomization, context?: HostElementMenuContext): CustomizedContextMenuEntry[];
/** The empty-canvas context menu after the host's customisation (empty when disabled). */
export declare function customizeCanvasContextMenuEntries(entries: readonly CanvasContextMenuEntry[], resolved: ResolvedCustomization, context?: HostCanvasMenuContext): CustomizedCanvasContextMenuEntry[];
/** True unless the host hid this File tab page. */
export declare function isBackstagePageVisible(resolved: ResolvedCustomization, page: BackstagePage): boolean;
/** Filter any `{ id: BackstagePage }` list (the nav rail) down to visible pages. */
export declare function customizeBackstageNav<T extends {
    id: BackstagePage;
}>(items: readonly T[], resolved: ResolvedCustomization): T[];
/** One File tab nav entry: a built-in page, or a host page (`host` set). */
export interface BackstageNavEntry {
    id: string;
    label: string;
    /** The i18n key of a built-in page's label; host labels are used as given. */
    labelKey?: string;
    group?: 'main' | 'footer';
    /** Set for a host page; mount its body as region `backstage.host.<id>`. */
    host?: HostBackstagePage;
}
/**
 * The File tab nav a binding renders: the visible built-in pages, then each
 * host page after the last built-in page of its group.
 */
export declare function backstageNavEntries<T extends {
    id: BackstagePage;
    label: string;
    labelKey?: string;
    group?: 'main' | 'footer';
}>(items: readonly T[], resolved: ResolvedCustomization): BackstageNavEntry[];
/** What the binding knows about the open deck that the customisation does not. */
export interface BackstageCardGate {
    /**
     * The binding's own edit state (its read-only prop, Protected View, ...),
     * combined with the host's `capabilities.edit`. Omitted means editable.
     */
    canEdit?: boolean | undefined;
    /** Whether the open deck has macros; `false` removes Save as .pptm, omitted keeps it. */
    hasMacros?: boolean | undefined;
}
/**
 * The cards whose command changes the file: Protect Presentation, Embed Fonts
 * and Version History (whose Restore replaces the open deck). A read-only deck
 * leaves them out, as the quick-access overflow menu does
 * (`isOverflowMenuEntryAvailable`); Inspect and Digital Signatures stay, since
 * their dialogs open read-only.
 */
export declare const FILE_CHANGING_BACKSTAGE_CARDS: ReadonlySet<BackstageCardId>;
/** True when the File tab offers card `id` for this customisation and deck. */
export declare function isBackstageCardAvailable(resolved: ResolvedCustomization, id: BackstageCardId, gate?: BackstageCardGate): boolean;
/**
 * Filter a page's action cards down to the ones the host kept and the deck
 * allows: a read-only deck (`gate.canEdit` false or `capabilities.edit:
 * false`) drops the cards that change the file, and a deck without macros
 * drops Save as .pptm.
 */
export declare function customizeBackstageCards<T extends Pick<BackstageCard, 'id'>>(cards: readonly T[], resolved: ResolvedCustomization, gate?: BackstageCardGate): T[];
//# sourceMappingURL=customization-surfaces.d.ts.map