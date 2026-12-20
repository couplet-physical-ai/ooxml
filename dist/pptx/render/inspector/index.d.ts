/**
 * Descriptor-driven inspector sections: the field model every binding's one
 * generic field renderer draws, and the section descriptors written once.
 *
 * @module render/inspector
 */
export { coerceInspectorFieldValue, inspectorFieldPatch, inspectorTogglePatch, resolveInspectorSections, } from './inspector-field-model.js';
export type { InspectorFieldControl, InspectorFieldDescriptor, InspectorFieldKind, InspectorFieldOption, InspectorFieldValue, InspectorFieldView, InspectorSectionDescriptor, InspectorSectionToggle, InspectorSectionView, } from './inspector-field-model.js';
export { inspectorOptionLabel } from './inspector-option-label.js';
export type { InspectorOptionTranslate } from './inspector-option-label.js';
export { createInspectorColorFields } from './inspector-color-fields.js';
export type { InspectorColorFieldsOptions } from './inspector-color-fields.js';
export type { ShapeEffectField, ShapeEffectSection, ShapeEffectTarget, } from './shape-effect-fields.js';
export { SHAPE_BEVEL_OPTIONS } from './shape-effect-fields-more.js';
export { SHAPE_EFFECT_SECTIONS } from './shape-effect-sections.js';
export { SHAPE_LINE_SECTION, SHAPE_LINE_SECTIONS } from './shape-line-fields.js';
export { DEFAULT_PATTERN_BACKGROUND, DEFAULT_PATTERN_PRESET, isUsableFillColor, SHAPE_FILL_MODE_OPTIONS, SHAPE_FILL_MODE_SECTION, SHAPE_FILL_MODE_SECTIONS, SHAPE_FILL_OPTIONS_SECTION, SHAPE_FILL_OPTIONS_SECTIONS, shapeFillColorOf, shapeFillModeChange, shapeFillModeOf, shapeFillOptionsSection, shapeFillOptionsSections, } from './shape-fill-fields.js';
export { SHAPE_GRADIENT_DIRECTION_FIELD, SHAPE_GRADIENT_KIND_FIELD, SHAPE_GRADIENT_KIND_OPTIONS, shapeGradientDirectionChange, shapeGradientDirectionOf, shapeGradientDirectionOptions, shapeGradientKindChange, shapeGradientKindOf, shapeGradientPresetChange, shapeGradientPresetField, shapeGradientPresetOptions, } from './shape-fill-gradient-fields.js';
export type { ShapeGradientKind } from './shape-fill-gradient-fields.js';
export { DEFAULT_PICTURE_TILE, pictureFillModeChange, SHAPE_PICTURE_FILL_FIELDS, } from './shape-fill-picture-fields.js';
export type { ShapeFillMode, ShapeFillSection, ShapeFillTarget } from './shape-fill-fields.js';
export { addShapeFillStop, editShapeFillStop, removeShapeFillStop, shapeFillStopsOf, } from './shape-fill-stops.js';
export type { ShapeFillStop } from './shape-fill-stops.js';
export { resolveShapeFillView, shapeFillPatch } from './shape-fill-actions.js';
export type { ShapeFillAction, ShapeFillActionContext, ShapeFillPatternSwatch, ShapeFillStopView, ShapeFillView, } from './shape-fill-actions.js';
export type { ShapeLineSection } from './shape-line-fields.js';
export { ELEMENT_GEOMETRY_SECTION, ELEMENT_GEOMETRY_SECTIONS, sizePositionSections, ZOOM_OPTIONS_SECTION, MIN_ELEMENT_SIZE, } from './element-geometry-fields.js';
export type { ElementGeometryPatch, ElementGeometrySection, ElementGeometryTarget, } from './element-geometry-fields.js';
export { TEXT_BOX_SECTION, TEXT_BOX_SECTIONS } from './text-box-fields.js';
export { ELEMENT_ALT_TEXT_SECTION, ELEMENT_ALT_TEXT_SECTIONS } from './element-alt-text-fields.js';
export type { ElementAltTextSection } from './element-alt-text-fields.js';
export { MAX_PICTURE_CROP_PERCENT, PICTURE_ADJUSTMENT_SECTION, PICTURE_ADJUSTMENT_SECTIONS, PICTURE_CROP_SECTION, PICTURE_CROP_SECTIONS, } from './picture-fields.js';
export type { PictureSection } from './picture-fields.js';
export { PICTURE_DEFAULT_COLOR_CHANGE, PICTURE_DEFAULT_COLOR_WASH, PICTURE_DEFAULT_DUOTONE, PICTURE_COLOR_WASH_SECTION, PICTURE_DUOTONE_SECTION, PICTURE_EFFECT_SECTIONS, PICTURE_RECOLOR_SECTION, pictureDuotonePresetPatch, } from './picture-effect-fields.js';
export type { PictureEffectSection } from './picture-effect-fields.js';
export { PICTURE_ARTISTIC_SECTION, PICTURE_ARTISTIC_SECTIONS } from './picture-artistic-fields.js';
export type { PictureArtisticSection } from './picture-artistic-fields.js';
export type { TextBoxSection, TextBoxTarget } from './text-box-fields.js';
export { CHARACTER_SPACING_SECTION, CHARACTER_SPACING_SECTIONS, PARAGRAPH_SPACING_SECTION, PARAGRAPH_SPACING_SECTIONS, } from './paragraph-fields.js';
export type { ParagraphFieldsSection, ParagraphFieldsTarget } from './paragraph-fields.js';
export { TABLE_OPTIONS_SECTION, TABLE_OPTIONS_SECTIONS } from './table-option-fields.js';
export type { TableOptionsSection, TableOptionsTarget } from './table-option-fields.js';
export { TABLE_CELL_MARGIN_SECTION, TABLE_CELL_SECTIONS, TABLE_CELL_TEXT_SECTION, } from './table-cell-fields.js';
export type { TableCellSection, TableCellTarget } from './table-cell-fields.js';
export { SLIDE_BACKGROUND_SECTION, SLIDE_BACKGROUND_SECTIONS } from './slide-background-fields.js';
export type { SlideBackgroundSection, SlideBackgroundTarget } from './slide-background-fields.js';
export { MEDIA_PLAYBACK_SECTION, MEDIA_PLAYBACK_SECTIONS } from './media-playback-fields.js';
export type { MediaPlaybackSection } from './media-playback-fields.js';
export { MEDIA_TRIM_SECTION, MEDIA_TRIM_SECTIONS } from './media-trim-fields.js';
export type { MediaTrimSection, MediaTrimTarget } from './media-trim-fields.js';
export { OLE_OBJECT_NAME_SECTION, OLE_OBJECT_NAME_SECTIONS, resolveOleSummaryRows, } from './ole-fields.js';
export type { OleSection, OleSummaryRow } from './ole-fields.js';
export { ACTION_SETTINGS_SECTION, ACTION_SETTINGS_SECTIONS, actionSettingsTargetOf, actionSettingsType, } from './action-settings-fields.js';
export type { ActionSettingsChange, ActionSettingsSection, ActionSettingsTarget, } from './action-settings-fields.js';
export { TEXT_EFFECT_SECTIONS } from './text-effect-fields.js';
export type { TextEffectSection, TextEffectTarget } from './text-effect-fields.js';
export { FORMAT_PANEL_SECTIONS, formatPanelIn } from './format-panel-sections.js';
export type { FormatPanelId } from './format-panel-sections.js';
export { FORMAT_SECTION_ATTRIBUTE, FORMAT_SECTION_IDS, formatElementCategory, hasFormatShapeEffect, isLineFormatElement, resolveFormatCategory, resolveFormatSections, } from './format-sections.js';
export type { FormatSectionId, FormatSectionOptions, FormatSectionView, FormatSelectionCategory, } from './format-sections.js';
export { formatMixedValue, formatSelectionElements, isFormatSectionMixed, } from './format-section-mixed.js';
export type { FormatFieldValue } from './format-section-mixed.js';
export { findFormatSection, formatSectionForAnchor, revealFormatSection, } from './format-section-reveal.js';
export { keepFormatChange } from './format-change.js';
export type { FormatChange } from './format-change.js';
export { formatEditPatch, planFormatFanOut } from './format-fan-out.js';
export type { FormatFanOutEntry } from './format-fan-out.js';
//# sourceMappingURL=index.d.ts.map