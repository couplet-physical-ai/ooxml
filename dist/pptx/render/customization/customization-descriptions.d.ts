/**
 * One-line English descriptions for the customisation ids that have no UI
 * label of their own (panels, features, dialogs, toolbar buttons, shortcut
 * commands). Used by the generated docs reference; the `Record` types make a
 * missing description a compile error.
 *
 * @module render/customization/customization-descriptions
 */
import type { EditorKeyActionName } from '../editor-keymap.js';
import type { ToolbarButtonId } from '../toolbar-actions.js';
import type { ViewerDialogRegionId, ViewerPanelRegionId } from './customization-regions.js';
import type { ViewerCapabilityId, ViewerDialogId, ViewerExportFormatId, ViewerFeatureId, ViewerPanelId } from './customization-types.js';
export declare const TOOLBAR_BUTTON_DESCRIPTIONS: Record<ToolbarButtonId, string>;
export declare const VIEWER_PANEL_DESCRIPTIONS: Record<ViewerPanelId, string>;
export declare const VIEWER_FEATURE_DESCRIPTIONS: Record<ViewerFeatureId, string>;
export declare const VIEWER_DIALOG_DESCRIPTIONS: Record<ViewerDialogId, string>;
export declare const VIEWER_CAPABILITY_DESCRIPTIONS: Record<ViewerCapabilityId, string>;
export declare const VIEWER_PANEL_REGION_DESCRIPTIONS: Record<ViewerPanelRegionId, string>;
export declare const VIEWER_DIALOG_REGION_DESCRIPTIONS: Record<ViewerDialogRegionId, string>;
export declare const VIEWER_EXPORT_FORMAT_DESCRIPTIONS: Record<ViewerExportFormatId, string>;
export declare const EDITOR_SHORTCUT_DESCRIPTIONS: Record<EditorKeyActionName, string>;
//# sourceMappingURL=customization-descriptions.d.ts.map