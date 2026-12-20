import { type RunFormatting } from 'ooxml-core/docx';
import { type TextMeasurer } from 'ooxml-core/docx/layout';
export interface ScaledSegment {
    from: number;
    to: number;
    css: string;
}
/** Reserve scaled advances while leaving source text available to the browser's caret/selection. */
export declare function scaledSegments(text: string, formatting: RunFormatting, family: string | undefined, measurer: TextMeasurer): ScaledSegment[];
/** Each editor owns its cache; replacing it when fonts load avoids measuring fallback faces forever. */
export declare function scaleMeasurer(): TextMeasurer;
