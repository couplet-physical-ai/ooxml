import type { FormatDialog } from './font-dialog.js';
import type { ZoomFit } from 'ooxml-core/docx/ui';
export interface ZoomHost {
    /** The current zoom, in percent. */
    percent(): number;
    setPercent(percent: number): void;
    /** Measure a page fit for the preview without applying it. */
    fitPercent(mode: ZoomFit): number;
    fit(mode: ZoomFit): void;
    restoreFocus(): void;
}
/** The zoom the field holds, clamped to the 10 to 500 percent Word allows; null when it is not a number. */
export declare function parseZoomPercent(text: string): number | null;
/**
 * Word's Zoom dialog: 200%, 100%, 75%, page width, whole page or a percentage, with a preview of
 * the text at that size. Text width, Wrap to window and page counts beyond two are not offered.
 */
export declare function createZoomDialog(host: ZoomHost): FormatDialog;
