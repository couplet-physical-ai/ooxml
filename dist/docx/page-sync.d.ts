import type { EditorCore } from './editor-core.js';
/** Payload of the `page-change` event. Pages are 1-based and come from the approximate layout. */
export interface PageChangeDetail {
    page: number;
    pageCount: number;
}
/** Emits `page-change` only when the page or the page count really changed. */
export declare class PageTracker {
    private readonly target;
    private last?;
    constructor(target: EventTarget);
    report(status: {
        current: number;
        total: number;
    } | null): void;
}
/**
 * Single source for page state: Print Layout's `pageStatus()` feeds the navigator rail, the
 * `page-change` event and (through `refreshControls`) the status bar. Outside Print Layout there is
 * no pagination, so nothing is reported and the rail explains why.
 */
export declare function syncPageState(core: EditorCore): void;
