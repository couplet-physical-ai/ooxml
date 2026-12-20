import { type DocumentModel, type RunFormatting } from 'ooxml-core/docx';
type Theme = NonNullable<DocumentModel['theme']>;
export declare function themeFontOf(formatting: RunFormatting, theme: Theme | undefined): string | undefined;
/** CSS for inherited run formatting; direct formatting still renders through the run's own marks. */
export declare function runFormattingCss(formatting: RunFormatting, theme?: Theme, direct?: RunFormatting, fontFallbacks?: DocumentModel['fontFallbacks']): string;
export {};
