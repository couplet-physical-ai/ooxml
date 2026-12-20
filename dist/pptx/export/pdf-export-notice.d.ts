/**
 * The one notice every binding shows after a vector PDF export that approximated something,
 * like the summary PowerPoint gives: counts first ("3 elements were saved as pictures; 1 font
 * was substituted"), each distinct approximation under Details. Built as a compatibility toast
 * (`CompatibilityWarningToast`) so it goes through the binding's existing toast stack, in the
 * viewer's language. No notice when nothing was approximated. Framework-free.
 */
import type { CompatibilityWarningToast, ToastMessagePart } from '../render/compatibility-warning-toasts.js';
import { type PdfExportDiagnostic } from './pdf-export-diagnostics.js';
/** The parts of a vector export result the notice reads. */
export interface PdfExportReportSource {
    readonly slides: readonly {
        readonly mode: 'vector' | 'picture';
        readonly pictures?: number;
        readonly diagnostics: readonly PdfExportDiagnostic[];
    }[];
    readonly diagnostics: readonly PdfExportDiagnostic[];
}
/** What a vector PDF approximated, counted. */
export interface PdfExportReportSummary {
    /** Elements drawn as pictures of just themselves. */
    pictures: number;
    /** Slides drawn as one picture each. */
    slidesAsPictures: number;
    /** Distinct font families written with another font. */
    fonts: number;
    /** Slides with something left out of the file. */
    omitted: number;
    /** Slides with effects drawn simpler than on the slide. */
    simplified: number;
}
/** Toast id of the PDF notice: a new export replaces the previous notice. */
export declare const PDF_EXPORT_NOTICE_ID = "pdf-export-report";
/** Toast code of the PDF notice (mirrored to `data-code`). */
export declare const PDF_EXPORT_NOTICE_CODE = "PDF_EXPORT_APPROXIMATED";
/** Count what `result` approximated. */
export declare function summarizePdfExport(result: PdfExportReportSource): PdfExportReportSummary;
/** Whether `summary` has anything to tell the user. */
export declare function hasPdfApproximations(summary: PdfExportReportSummary): boolean;
/** The translatable count sentences of `summary`, in notice order (non-zero counts only). */
export declare function pdfExportSummaryParts(summary: PdfExportReportSummary): ToastMessagePart[];
/**
 * The translatable Details line of one diagnostic. A font diagnostic without a family is the
 * default font (`...DefaultFamily` keys).
 */
export declare function pdfDiagnosticMessage(diagnostic: PdfExportDiagnostic): ToastMessagePart;
/**
 * The toast a binding shows after a vector PDF export, or `undefined` when nothing was
 * approximated (no notice then).
 */
export declare function pdfExportNoticeToast(result: PdfExportReportSource | undefined): CompatibilityWarningToast | undefined;
//# sourceMappingURL=pdf-export-notice.d.ts.map