import type { LineNumberMark } from 'ooxml-core/docx/pdf-export';
export { lineNumberMarks, pageLineNumberMarks, suppressedLineNumberParagraphs, type LineNumberMark, type PrintLineNumbering, } from 'ooxml-core/docx/pdf-export';
/** A line number as a Print Layout label. */
export declare function lineNumberLabel(mark: LineNumberMark): HTMLElement;
