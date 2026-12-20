import type { BackstagePage } from '../backstage.js';
import type { BackstageCardId } from '../backstage-cards.js';
import type { ToolbarTabId } from '../toolbar-actions.js';
import type { ViewerBackstageRegionId, ViewerRegionId } from './customization-regions.js';
import type { OptionsPageId, OptionsSectionId, OptionsSettingId } from './customization-types.js';
export declare const RIBBON_TAB_IDS: readonly ToolbarTabId[];
export declare const TOOLBAR_BUTTON_IDS: readonly ["share", "broadcast", "export", "undo", "redo", "record", "notes", "fullscreen", "zoom", "navigation", "mergeShapes", "crop"];
export declare const OPTIONS_PAGE_IDS: readonly OptionsPageId[];
export declare const OPTIONS_SECTION_IDS: readonly OptionsSectionId[];
export declare const OPTIONS_SETTING_IDS: readonly OptionsSettingId[];
export declare const BACKSTAGE_PAGE_IDS: readonly BackstagePage[];
export declare const BACKSTAGE_CARD_IDS: readonly BackstageCardId[];
export declare const ELEMENT_CONTEXT_MENU_COMMAND_IDS: readonly ["copy", "cut", "paste", "duplicate", "edit-text", "edit-points", "bring-forward", "send-backward", "bring-front", "send-back", "ai-ask", "ai-fix", "comment", "hyperlink", "table-insert-row-above", "table-insert-row-below", "table-delete-row", "table-insert-col-left", "table-insert-col-right", "table-delete-col", "table-merge-selected", "table-merge-right", "table-merge-down", "table-split", "group", "ungroup", "crop", "merge-union", "merge-combine", "merge-fragment", "merge-intersect", "merge-subtract", "save-as-picture", "edit-alt-text", "size-and-position", "format-shape", "format-chart-element", "delete"];
export declare const CANVAS_CONTEXT_MENU_COMMAND_IDS: readonly ["paste", "layout", "reset-slide", "format-background", "grid-and-guides", "ruler"];
export declare const EDITOR_SHORTCUT_ACTION_IDS: readonly ["undo", "redo", "copy", "cut", "paste", "duplicate", "delete", "selectAll", "group", "ungroup", "nudge", "prevSlide", "nextSlide", "escape", "find", "findReplace", "toggleShortcuts", "alignLeft", "alignCenter", "alignRight", "alignJustify", "increaseFontSize", "decreaseFontSize", "copyFormat", "pasteFormat", "newSlide", "hyperlink", "clearFormatting", "cycleSelectionNext", "cycleSelectionPrev", "editText", "pasteSpecial"];
export declare const VIEWER_PANEL_IDS: readonly ["statusBar", "slidesPane", "inspector", "notes", "quickAccessToolbar", "titleBar", "selectionPane", "findReplace", "accessibilityPane", "comparePane"];
export declare const VIEWER_FEATURE_IDS: readonly ["ai", "collaboration", "comments", "presentMode", "editPoints"];
export declare const EDIT_POINTS_MENU_COMMAND_IDS: readonly ["add-point", "delete-point", "delete-segment", "open-path", "close-path", "smooth-point", "straight-point", "corner-point", "straight-segment", "curved-segment", "exit"];
export declare const DRAWING_TOOL_IDS: readonly ["freeformShape", "curve"];
export declare const VIEWER_DIALOG_IDS: readonly ["options", "share", "broadcast", "print", "export", "hyperlink", "equation", "pasteSpecial", "slideTemplates", "passwordProtection", "signatures"];
export declare const VIEWER_CAPABILITY_IDS: readonly ["edit", "export", "print", "share", "copy", "present", "comment"];
export declare const VIEWER_PANEL_REGION_IDS: readonly ["inspector", "slidesPane", "notes", "statusBar"];
export declare const VIEWER_DIALOG_REGION_IDS: readonly ["dialog.options", "dialog.share", "dialog.broadcast", "dialog.print"];
export declare const VIEWER_BACKSTAGE_REGION_IDS: readonly ViewerBackstageRegionId[];
/** Every replaceable region: panels, dialogs, then File tab pages. */
export declare const VIEWER_REGION_IDS: readonly ViewerRegionId[];
export declare const VIEWER_EXPORT_FORMAT_IDS: readonly ["pdf", "png", "video", "gif", "json", "copyImage"];
//# sourceMappingURL=customization-catalog.d.ts.map