import type { DynamicFilterType, FilterColumnKind } from 'ooxml-core/xlsx';
import type { CustomAutoFilterProps } from '../dialogs/custom-autofilter.js';
export interface PresetItem {
    /** English key. */
    label: string;
    separatorBefore?: boolean;
    /** Opens the Custom AutoFilter dialog. */
    custom?: CustomAutoFilterProps;
    /** Opens the Top 10 dialog. */
    top10?: true;
    /** Applies a dynamic filter directly. */
    dynamic?: DynamicFilterType;
    children?: PresetItem[];
}
export declare function presetItems(kind: FilterColumnKind): PresetItem[];
/** The submenu title for a column kind. */
export declare const presetTitle: (kind: FilterColumnKind) => string;
/** Sort menu labels for a column kind, ascending then descending. */
export declare const sortLabels: (kind: FilterColumnKind) => [string, string];
