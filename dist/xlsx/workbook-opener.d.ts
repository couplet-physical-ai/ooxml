/**
 * Opens workbook files. The page reads every file itself, as it always has. A file that asks for a
 * full calculation on open (`calcPr fullCalcOnLoad`) is first calculated on the page, briefly: for
 * at most as long as reading it took (and no less than a quarter of a second), with no formula
 * allowed more than a quarter of a second of work. Most workbooks finish there, as fast as before.
 * One that does not is sent to a worker (`xlsx-open-worker.ts`), which reads the file again,
 * runs the whole calculation off the page under a time limit and posts back only the cells it
 * wrote, so slow formulas never freeze the editor for long and nothing large is copied between
 * threads. Past the limit the formulas it did not finish show the values the file was saved
 * with. Where workers are unavailable (no `Worker`, or the worker script cannot start) the
 * calculation runs on the page, under the same time limit.
 */
import { type CalculatedCells, type CalculationStop, type Workbook } from 'ooxml-core/xlsx';
import { type WorkbookReadOptions } from './workbook-read.js';
/** What the worker is asked to calculate. */
export interface CalculateRequest extends WorkbookReadOptions {
    bytes: ArrayBuffer;
    /** How long the calculation may run before it stops. */
    timeLimitMs: number;
}
/** What the worker tells: it started, it read the file, or how the calculation ended. */
export type CalculateResponse = {
    kind: 'ready';
} | {
    kind: 'read';
} | {
    kind: 'done';
    cells: CalculatedCells;
}
/** The file does not ask for a calculation after all. */
 | {
    kind: 'skipped';
} | {
    kind: 'stopped';
    reason: CalculationStop;
} | {
    kind: 'error';
    message: string;
};
export interface OpenOptions extends WorkbookReadOptions {
    /** The editor will calculate after preparing the workbook, with host providers on the page. */
    deferCalculation?: boolean;
}
export interface OpenedWorkbook {
    workbook: Workbook;
    /** Whether the calculation the file asks for on open ran to the end. */
    calculated: boolean;
    /** It stopped early, so some or all formulas show the values the file was saved with. */
    calculationStopped: boolean;
}
export type WorkbookOpener = (bytes: Uint8Array | ArrayBuffer, options: OpenOptions) => Promise<OpenedWorkbook>;
export interface WorkerLike {
    onmessage: ((event: MessageEvent) => void) | null;
    onerror: ((event: ErrorEvent) => void) | null;
    postMessage(message: CalculateRequest, transfer: Transferable[]): void;
    terminate(): void;
}
export type WorkerFactory = () => WorkerLike;
export interface OpenLimits {
    /** The least time the page may calculate before it leaves the rest to a worker. */
    pageMs: number;
    /** The most work one formula may need on the page (units of `MAX_FORMULA_WORK`). */
    pageWorkCap: number;
    /** How long a new worker may take to start; past it the page calculates instead. */
    startMs: number;
    /** How long the worker may take to read the file before its calculation is abandoned. */
    readMs: number;
    /** How long the calculation on open may run. */
    calculateMs: number;
}
export declare const DEFAULT_OPEN_LIMITS: OpenLimits;
/**
 * Opens workbooks on the page, calculating those that ask for it in a worker from `factory` (by
 * default the bundled `xlsx-open-worker.js`), or on the page where workers are unavailable.
 */
export declare function createWorkbookOpener(factory?: WorkerFactory, limits?: OpenLimits): WorkbookOpener;
