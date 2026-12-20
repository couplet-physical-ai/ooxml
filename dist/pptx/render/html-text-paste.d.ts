import type { DrawingParagraph, HtmlTextPasteLimits } from 'ooxml-core/drawingml';
import type { TextSegment, TextStyle } from 'ooxml-core/pptx';
/** The text paste choices PowerPoint offers (Picture applies to shapes only). */
export type TextPasteFormat = 'keep-source-formatting' | 'use-destination-theme' | 'keep-text-only';
/** Whether converted paragraphs carry anything a plain-text paste would lose. */
export declare function hasRichPasteContent(paragraphs: readonly DrawingParagraph[]): boolean;
/**
 * Pasted clipboard HTML as segments in `format`, every run over `destination` (the style at the
 * caret). Paragraphs after the first carry their own bullets, levels and alignment; the first
 * merges into the destination paragraph. `undefined` when the HTML holds no text.
 */
export declare function htmlToPasteSegments(html: string, destination: TextStyle, format?: TextPasteFormat, limits?: Partial<HtmlTextPasteLimits>, target?: 'inline' | 'text-box'): {
    segments: TextSegment[];
    text: string;
    rich: boolean;
} | undefined;
/** The run style at body offset `offset`: the run the caret follows, else the one it precedes. */
export declare function styleAtOffset(segments: readonly TextSegment[], offset: number, fallback?: TextStyle): TextStyle;
/**
 * Replaces body offsets `start..end` with `inserted`. The first pasted paragraph joins the
 * paragraph the selection starts in and keeps that paragraph's properties.
 */
export declare function spliceTextSegments(segments: readonly TextSegment[], start: number, end: number, inserted: readonly TextSegment[]): TextSegment[];
/** The body text of segments, breaks as `\n`. */
export declare function segmentsBodyText(segments: readonly TextSegment[]): string;
//# sourceMappingURL=html-text-paste.d.ts.map