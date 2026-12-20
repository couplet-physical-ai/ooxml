import type { Workbook } from 'ooxml-core/xlsx';
import type { HostFont } from '../fonts/host-font-keys.js';
export { buildPrintHtml } from './print-pages.js';
export { cellCss } from './print-cell.js';
export { printRange } from 'ooxml-core/xlsx';
/** How long a print frame may stay without `afterprint` before it is removed anyway. */
export declare const PRINT_FRAME_TIMEOUT_MS = 60000;
/**
 * Prints through a hidden frame so the editor page itself is never reflowed. The frame is removed
 * on `afterprint` (some browsers return from `print()` before the dialog closes, so removing it
 * then would cancel the job), on the next print, or after a long safety timeout. With
 * `waitForFonts` (the host's font files written into `html`, `print-fonts.ts`) it prints once the
 * frame's faces have loaded.
 */
export declare function printHtml(doc: Document, html: string, waitForFonts?: (frame: Document) => Promise<void>): void;
/**
 * Prints the active sheet of `workbook`, with the host's font files (`fonts`) when given (their
 * code loads only then).
 */
export declare function printWorkbook(doc: Document, workbook: Workbook, sheetIndex: number, title: string, fonts?: readonly HostFont[]): Promise<void>;
