import type { EditorContext } from 'ooxml-core/xlsx/ui';
export declare const ZOOM_MIN = 10;
export declare const ZOOM_MAX = 400;
export type StatKey = 'average' | 'count' | 'numericCount' | 'min' | 'max' | 'sum';
declare const MODE_LABELS: {
    readonly ready: 'Ready';
    readonly enter: 'Enter';
    readonly edit: 'Edit';
    readonly point: 'Point';
};
type CellMode = keyof typeof MODE_LABELS;
/** Excel's mode indicator: the grid's own `mode()` when it has one, else Ready / Edit. */
export declare function cellMode(ctx: EditorContext): CellMode;
export interface StatusBarHandlers {
    showNotes(): void;
    /**
     * False while the File tab is hidden: the notes button opens File > Info, so it goes too, and the
     * signature badge and notice show their state without opening anything.
     */
    infoAvailable?(): boolean;
    setZoom(percent: number): void;
}
export interface StatusBar {
    readonly element: HTMLElement;
    /** The signature load notice, which the shell places under the ribbon. */
    readonly signatureNotice: HTMLElement;
    refresh(): void;
    relocalize(): void;
}
/** The statistics text for the current selection, or '' when Excel shows none (one cell). */
export declare function statisticsText(ctx: EditorContext, shown: ReadonlySet<StatKey>, limit?: number): string;
export declare function createStatusBar(ctx: EditorContext, handlers: StatusBarHandlers): StatusBar;
export {};
