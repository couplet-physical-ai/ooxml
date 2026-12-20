/**
 * What a vector PDF export approximated, as structured codes with parameters: no sentence is
 * baked in, so every binding shows the same notice in the viewer's language (the
 * `pptx.pdfExport.diagnostic.<code>` keys). The collector and painter add to a
 * {@link PdfDiagnosticSet}; the export result carries the list. Framework-free.
 */
import { type PdfSvgNoteCode } from 'ooxml-core/pdf/write';
/** An element (or its effect) is drawn as a picture of just that element. */
export declare const PDF_PICTURE_CODES: readonly ['filterAsPicture', 'blendAsPicture', 'threeDAsPicture', 'mediaAsPicture', 'textShadowAsPicture', 'svgAsPicture', 'fillTextAsPicture', 'boxFillAsPicture', 'borderAsPicture', 'shadowAsPicture', 'verticalTextAsPicture', 'textColourAsPicture', 'complexScriptAsPicture', 'noFontTextAsPicture'];
/** A whole slide is one picture (its text kept searchable). */
export declare const PDF_SLIDE_CODES: readonly ['slideTooMuchText', 'slideTooManyEffects', 'slideNotCaptured'];
/** Something could not be written at all and is missing from the file. */
export declare const PDF_OMITTED_CODES: readonly ['backgroundPictureMissing', 'pictureMissing', 'effectMissing', 'drawingPartMissing', 'unsearchableText'];
/** A font the slide asks for is not the one in the file (params `family`, `substitute`). */
export declare const PDF_FONT_CODES: readonly ['fontStandard', 'fontSubstituted'];
/** Drawn as vector graphics, but simpler than on the slide. */
export declare const PDF_SIMPLIFIED_CODES: readonly ["groupOpacity", ...("bevelDropped" | "filterDropped" | "glowApproximated" | "gradientFlatFill" | "gradientOpacityAveraged" | "gradientOutlineFlat" | "gradientSpreadApproximated" | "groupPerspectiveAffine" | "perspectiveParallel" | "reflectionDropped" | "shadowBlurDropped" | "solid3dFlat")[]];
/** Information only: not an approximation by itself. */
export declare const PDF_NOTE_CODES: readonly ['searchableText'];
export type PdfExportDiagnosticCode = (typeof PDF_PICTURE_CODES)[number] | (typeof PDF_SLIDE_CODES)[number] | (typeof PDF_OMITTED_CODES)[number] | (typeof PDF_FONT_CODES)[number] | (typeof PDF_NOTE_CODES)[number] | 'groupOpacity' | PdfSvgNoteCode;
export type PdfExportDiagnosticCategory = 'picture' | 'slide' | 'omitted' | 'font' | 'simplified' | 'note';
/** One thing a vector PDF approximated. */
export interface PdfExportDiagnostic {
    readonly code: PdfExportDiagnosticCode;
    /** Interpolated into the message (`family`, `substitute`). */
    readonly params?: Readonly<Record<string, string>>;
}
/** Every code, in the order the notice lists them. */
export declare const PDF_EXPORT_DIAGNOSTIC_CODES: readonly PdfExportDiagnosticCode[];
/** What kind of approximation `code` is. */
export declare function pdfDiagnosticCategory(code: PdfExportDiagnosticCode): PdfExportDiagnosticCategory;
/** The dictionary key of the message for `code`. */
export declare function pdfDiagnosticMessageKey(code: PdfExportDiagnosticCode): string;
/** Distinct diagnostics in the order first seen (same code and params count once). */
export declare class PdfDiagnosticSet {
    #private;
    add(code: PdfExportDiagnosticCode, params?: Readonly<Record<string, string>>): void;
    addAll(diagnostics: Iterable<PdfExportDiagnostic>): void;
    get size(): number;
    toArray(): PdfExportDiagnostic[];
}
/** `diagnostics` without repeats (same code and params), first seen first. */
export declare function distinctPdfDiagnostics(diagnostics: Iterable<PdfExportDiagnostic>): PdfExportDiagnostic[];
//# sourceMappingURL=pdf-export-diagnostics.d.ts.map