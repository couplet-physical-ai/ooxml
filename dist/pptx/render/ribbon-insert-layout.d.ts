import type { InsertLabel, RibbonInsertAction, RibbonInsertState } from './ribbon-insert-state.js';
export interface InsertMenuEntry {
    id: string;
    label: InsertLabel;
    /** Absent when the editor has no such feature: the entry is listed, disabled. */
    intent?: RibbonInsertAction;
}
/** Controls whose dropdown is built from a catalogue or the host's layouts. */
export type InsertSpecialMenu = 'layouts' | 'shapes' | 'chart' | 'action';
export interface InsertControlSpec {
    /** Public customization id, `insert.<group>.<control>`. */
    control: string;
    icon: string;
    label: InsertLabel;
    /** ScreenTip description under the title. */
    tip: InsertLabel;
    /** Large (icon over label) or small (icon beside label, stacked three high). */
    large: boolean;
    /** The click action, or the split button's main action. */
    intent?: RibbonInsertAction;
    menu?: readonly InsertMenuEntry[];
    /** Main action on top, dropdown chevron below. */
    split?: boolean;
    special?: InsertSpecialMenu;
    /** A grid drawn above the entries: the Table size picker. */
    picker?: 'table';
    /** Hidden (not just disabled) when the host reports the capability missing. */
    capability?: 'chart' | 'headerFooter' | 'field';
}
export interface InsertGroupSpec {
    id: string;
    /** A nested array is a stack of small controls. */
    items: readonly (InsertControlSpec | readonly InsertControlSpec[])[];
}
export declare const INSERT_GROUPS: readonly InsertGroupSpec[];
/**
 * How a narrow window shrinks the tab. Every group steps large, then small with labels, then
 * small icons only, and only then becomes a popup; groups give way in ascending `priority`
 * (ties: right to left). `lowValue` groups hold nothing the editor can run today, so they
 * become popups before any working group loses its large buttons.
 */
export declare const INSERT_GROUP_SCALING: Readonly<Record<string, {
    priority: number;
    lowValue?: boolean;
}>>;
/** What the element needs to draw one control. */
export interface InsertControlStatus {
    hidden: boolean;
    disabled: boolean;
    reason: 'unsupported' | 'readOnly' | 'selection' | 'existingCameo' | null;
}
/** An entry is enabled when the host can act on its intent right now. */
export declare function insertEntryEnabled(state: RibbonInsertState, item: InsertMenuEntry): boolean;
export declare function insertControlStatus(state: RibbonInsertState, spec: InsertControlSpec): InsertControlStatus;
//# sourceMappingURL=ribbon-insert-layout.d.ts.map