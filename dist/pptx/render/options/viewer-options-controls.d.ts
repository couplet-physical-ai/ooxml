import type { ViewerOptionsGroupId } from './viewer-options.js';
/**
 * Control/section/tab descriptor types for the File > Options schema, plus
 * the terse constructors the tab-definition modules build panes with.
 */
export type ViewerOptionsTabId = 'general' | 'proofing' | 'save' | 'language' | 'accessibility' | 'advanced' | 'ribbon' | 'quickAccess' | 'addIns' | 'trust';
export interface ViewerOptionsSelectChoice {
    value: string;
    labelKey: string;
}
interface ControlBase {
    group: ViewerOptionsGroupId;
    key: string;
    labelKey: string;
    /** Optional "(i)" tooltip body, mirroring PowerPoint's info bubbles. */
    infoKey?: string;
    /** Renders indented under the preceding control, PowerPoint-style. */
    indent?: boolean;
    /**
     * The host locked this setting (see `customizeOptionsTabs`): render the
     * control disabled. Never set by the static schema itself.
     */
    readOnly?: boolean;
}
export interface ViewerOptionsToggleControl extends ControlBase {
    kind: 'toggle';
}
export interface ViewerOptionsSelectControl extends ControlBase {
    kind: 'select';
    choices: readonly ViewerOptionsSelectChoice[];
}
export interface ViewerOptionsNumberControl extends ControlBase {
    kind: 'number';
    min: number;
    max: number;
    step?: number;
    unitKey?: string;
}
export interface ViewerOptionsTextControl extends ControlBase {
    kind: 'text';
    maxLength?: number;
}
export type ViewerOptionsControl = ViewerOptionsToggleControl | ViewerOptionsSelectControl | ViewerOptionsNumberControl | ViewerOptionsTextControl;
export interface ViewerOptionsSection {
    id: string;
    titleKey: string;
    /** Optional explanatory paragraph under the section title. */
    descriptionKey?: string;
    /** Marks a bespoke block a binding renders itself (e.g. the theme picker). */
    special?: 'themePicker' | 'clearCache' | 'shortcutReference' | 'customFonts';
    controls: readonly ViewerOptionsControl[];
}
export interface ViewerOptionsTabDefinition {
    id: ViewerOptionsTabId;
    labelKey: string;
    /** Headline shown at the top of the pane. */
    descriptionKey: string;
    /** Pane needing a bespoke view instead of (or on top of) `sections`. */
    custom?: 'language' | 'ribbon' | 'quickAccess' | 'addIns';
    sections: readonly ViewerOptionsSection[];
}
export declare function toggle(group: ViewerOptionsGroupId, key: string, labelKey: string, extra?: Partial<Pick<ViewerOptionsToggleControl, 'infoKey' | 'indent'>>): ViewerOptionsToggleControl;
export declare function select(group: ViewerOptionsGroupId, key: string, labelKey: string, choiceList: readonly ViewerOptionsSelectChoice[]): ViewerOptionsSelectControl;
export declare function numberControl(group: ViewerOptionsGroupId, key: string, labelKey: string, min: number, max: number, unitKey?: string): ViewerOptionsNumberControl;
/**
 * Clamp a File > Options number-control edit into its schema range.
 *
 * Returns `undefined` when `raw` does not parse to a finite number, so the
 * caller can skip the commit and leave the field's prior value in place
 * (matches the behaviour every binding except one already had).
 */
export declare function clampOptionNumber(raw: string, min: number, max: number): number | undefined;
export declare function textControl(group: ViewerOptionsGroupId, key: string, labelKey: string): ViewerOptionsTextControl;
export declare function choices(prefix: string, values: readonly string[]): ViewerOptionsSelectChoice[];
export declare const SCREEN_TIP_CHOICES: ViewerOptionsSelectChoice[];
export {};
//# sourceMappingURL=viewer-options-controls.d.ts.map