import { type TextMeasurer } from 'ooxml-core/docx/layout';
export interface CanvasMeasurerOptions {
    /**
     * Measure widths at the drawn size, as the browser lays DOM text out, instead of Word's exact
     * widths. For spans the browser draws itself (the editing view's scaled text), which must
     * match its layout even where it hints advances to whole pixels (Linux Chromium).
     */
    drawnWidths?: boolean;
}
/**
 * Browser measurer backed by an offscreen `<canvas>` 2D context. Falls back to
 * the fake measurer's formula if no canvas is available (SSR, jsdom without
 * canvas support), so callers never need to branch on environment.
 */
export declare function createCanvasMeasurer(options?: CanvasMeasurerOptions): TextMeasurer;
