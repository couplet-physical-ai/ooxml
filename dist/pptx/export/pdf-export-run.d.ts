/**
 * File > Save as PDF as every binding runs it: vector pages (`exportSlidesVectorPdf`) unless
 * Options > Advanced > "Save slides as pictures" asks for the earlier one-picture-per-slide
 * export, which the binding keeps as `pictures`. Framework-free: the binding supplies its own
 * capture stage, picture export, download and toast stack.
 */
import type { PdfFontFile } from 'ooxml-core/pdf/write';
import type { PdfExportSettings } from '../render/options/viewer-options-apply.js';
import type { CompatibilityWarningToast } from '../render/compatibility-warning-toasts.js';
import { type VectorPdfExportOptions, type VectorPdfExportResult } from './pdf-vector-export-entry.js';
export interface RunPdfExportOptions {
    settings: PdfExportSettings;
    /** Everything the vector export needs; hidden slides follow `settings` unless set here. */
    vector: VectorPdfExportOptions;
    /**
     * The viewer's host fonts (`createPptxHostFonts`): their files are embedded ahead of
     * `vector.fonts` (a host face wins over another file for the same family and style).
     */
    hostFonts?: {
        pdfFonts(): Promise<PdfFontFile[]>;
    } | null | undefined;
    /** The binding's picture export (the compatibility option). */
    pictures: () => Promise<void>;
    /** Save the finished PDF (a download, or the host's storage). */
    save: (blob: Blob) => void | Promise<void>;
    /** Told what the vector export approximated, when it approximated anything. */
    onApproximated?: (result: VectorPdfExportResult) => void;
    /**
     * Show the binding's one non-blocking notice (its compatibility toast stack) about a failure or
     * the vector export's approximations. Not called for cancellation or a clean save.
     */
    notify?: (toast: CompatibilityWarningToast) => void;
    /**
     * Dismiss an earlier PDF approximation or failure notice by id when another export succeeds with
     * no approximations.
     */
    dismissNotice?: (id: string) => void;
}
/** The prefix of the console note listing what a vector PDF approximated. */
export declare const PDF_EXPORT_REPORT_PREFIX = "[pptx-viewer] PDF export:";
/** Run the PDF export the settings ask for; resolves to the vector result, if one was made. */
export declare function runPdfExport(options: RunPdfExportOptions): Promise<VectorPdfExportResult | undefined>;
//# sourceMappingURL=pdf-export-run.d.ts.map