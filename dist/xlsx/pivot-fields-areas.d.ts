import { type PivotArea, type PivotAreaItem } from 'ooxml-core/xlsx';
import type { Dragged, PaneHost, PaneState } from './pivot-fields-host.js';
/** The moves, removal and settings of the area entries, shared by keys, drops and the item menu. */
export declare function areaActions(host: PaneHost): {
    moveTo: (item: Dragged, to: PivotArea, at?: number) => void;
    removeItem: (item: PivotAreaItem) => void;
    menuAt: (item: PivotAreaItem, x: number, y: number, restore: HTMLElement | null) => void;
};
type Actions = ReturnType<typeof areaActions>;
export declare function focusArea(areas: HTMLElement, area: PivotArea, index: number): void;
/** The four areas as listboxes of draggable entries. */
export declare function renderAreas(host: PaneHost, actions: Actions, areas: HTMLElement, current: PaneState, reason: string | undefined): void;
export {};
