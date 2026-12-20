/**
 * The cross-cutting rules that turn one host switch into every UI path it
 * implies, kept apart from `customization-resolve.ts` so each table reads as
 * data:
 *
 *  - `capabilities` rewrite into the dialogs, features and command lists they
 *    stand for (`export: false` hides the Export dialog and Save As, and so on);
 *  - each dialog and panel lists the toolbar buttons, ribbon controls, menu
 *    entries, shortcuts, File pages and cards that open it, so hiding the
 *    dialog or panel hides its entry points too.
 *
 * @module render/customization/customization-entry-points
 */
import type { BackstagePage } from '../backstage.js';
import { type BackstageCardId } from '../backstage-cards.js';
import type { ContextMenuCommandId } from '../context-menu-commands.js';
import type { EditorKeyActionName } from '../editor-keymap.js';
import type { ToolbarActionId } from '../toolbar-actions.js';
import type { ViewerCustomization, ViewerDialogId, ViewerFeatureId, ViewerPanelId } from './customization-types.js';
import type { RibbonControlId, RibbonGroupId } from './ribbon-control-ids.js';
/** Every UI path that opens one dialog or panel. All lists optional. */
export interface EntryPoints {
    actions?: readonly ToolbarActionId[];
    controls?: readonly RibbonControlId[];
    groups?: readonly RibbonGroupId[];
    elementCommands?: readonly ContextMenuCommandId[];
    shortcuts?: readonly EditorKeyActionName[];
    pages?: readonly BackstagePage[];
    cards?: readonly BackstageCardId[];
}
/** Which entry points each dialog owns. */
export declare const DIALOG_ENTRY_POINTS: Readonly<Record<ViewerDialogId, EntryPoints>>;
/**
 * Which entry points each panel owns. The panels without a row here are
 * always-on chrome with no button that opens them.
 */
export declare const PANEL_ENTRY_POINTS: Readonly<Partial<Record<ViewerPanelId, EntryPoints>>>;
/** Which entry points each switched-off feature removes (beyond its own panels). */
export declare const FEATURE_ENTRY_POINTS: Readonly<Partial<Record<ViewerFeatureId, EntryPoints>>>;
/**
 * Rewrite `capabilities` into the plain lists they stand for, so the rest of
 * the resolver (and every binding) only ever reads hidden / disabled lists.
 * `edit` is not rewritten: it is read directly (`isEditingAllowed`).
 */
export declare function expandCapabilities(c: ViewerCustomization): ViewerCustomization;
//# sourceMappingURL=customization-entry-points.d.ts.map