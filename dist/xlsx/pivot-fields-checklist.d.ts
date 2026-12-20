import type { PaneHost, PaneState } from './pivot-fields-host.js';
export declare const DRAG = "application/x-xve-pivot-field";
/** The field checklist: a checkbox per source field, filtered by the search text, draggable. */
export declare function renderChecklist(host: PaneHost, list: HTMLElement, current: PaneState, search: string, reason: string | undefined, onChecked: (name: string | undefined) => void): void;
