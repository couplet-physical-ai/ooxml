/**
 * action-buttons.ts: Action-button insertion (Insert > Action) shared across
 * bindings. Builds the OOXML built-in action-button shapes: a labelled
 * `#4472C4` button carrying a slide-navigation `actionClick` for the nav presets.
 */
import type { ActionButtonPreset, PptxElement } from 'ooxml-core/pptx';
/** Dictionary key of an action button's name (Insert > Action menu), by shape type. */
export declare function actionButtonLabelKey(shapeType: string): string;
/** Whether `shapeType` is a known OOXML action button. */
export declare function isActionButton(shapeType: string): boolean;
/**
 * Build an action-button `shape` element, or `null` for an unknown shape type.
 * The element is positioned at (0,0) at default size; the caller centres it.
 */
export declare function buildActionButtonElement(shapeType: string, id: string): PptxElement | null;
/**
 * The 12 OOXML built-in action-button presets (11 with glyphs + Blank): shape
 * type, label, default action, and an SVG `iconPath` glyph rendered inside the
 * button on the slide. Shared by every binding's Insert > Action gallery and
 * the on-canvas glyph overlay.
 */
export declare const ACTION_BUTTON_PRESETS: ActionButtonPreset[];
/** Map from action-button shape type to its default action type. */
export declare const ACTION_BUTTON_DEFAULT_ACTIONS: Record<string, ActionButtonPreset['defaultAction']>;
//# sourceMappingURL=action-buttons.d.ts.map