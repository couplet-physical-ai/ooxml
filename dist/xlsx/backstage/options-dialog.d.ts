import type { BackstageHost } from './parts.js';
export interface ExcelOptions {
    readonly element: HTMLElement;
    /** Opens File > Options on a category (General when unset). */
    show(category?: string): void;
    /** Rebuilds the text after the display language changed. */
    relocalize(): void;
}
/**
 * The shared Options dialog filled with Excel's settings. OK applies the edited values through
 * `host.setOption`; Customize Ribbon applies as it is edited and Cancel puts the ribbon back.
 */
export declare function createExcelOptions(host: BackstageHost): ExcelOptions;
