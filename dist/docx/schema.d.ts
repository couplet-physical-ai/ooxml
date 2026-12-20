import { Schema } from 'prosemirror-model';
export { wordHighlightColors } from 'ooxml-core/docx/ui';
/** Single line spacing as a multiple of the font size, close to Calibri's and Arial's metrics. */
export declare const NATURAL_LINE_HEIGHT = 1.2;
export declare function paragraphStyle(attrs: Record<string, unknown>): string;
export declare const schema: Schema<"commentPoint" | "doc" | "equation" | "fieldMarker" | "hardBreak" | "image" | "nestedTablePreview" | "noteReference" | "pageBreak" | "paragraph" | "ruby" | "table" | "tableCell" | "tableRow" | "text", "bold" | "characterStyle" | "comment" | "contentControl" | "deletion" | "field" | "font" | "highlight" | "inlineCommentAnchors" | "insertion" | "italic" | "language" | "link" | "runProperties" | "runRtl" | "strike" | "underline" | "verticalAlign">;
