import { type RibbonActionId } from 'ooxml-core/docx/ui';
export declare function reapplyRibbonVisibility(toolbar: HTMLElement): void;
/** Stable action id of a ribbon control (looked up from its English label, whatever the locale). */
export declare function ribbonControlId(control: HTMLElement): RibbonActionId | null;
/**
 * Applies `showToolbar` and `hiddenActions` to the ribbon, with the user's saved Customize Ribbon
 * layout (the commands they hid and the order they chose). Groups and tabs whose controls are all
 * hidden are hidden too, and the active tab moves to the first visible one. Unknown ids are ignored.
 */
export declare function applyRibbonVisibility(toolbar: HTMLElement, showToolbar: boolean, hiddenActions: readonly RibbonActionId[]): void;
