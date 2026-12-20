/**
 * "Change Case" text mutation (PowerPoint's Aa dropdown: Sentence case, lower,
 * UPPER, Capitalize Each Word, tOGGLE cASE). Unlike `textCaps` (a purely
 * visual `text-transform`-style render hint), these modes rewrite the actual
 * characters, matching PowerPoint's own behaviour. Framework-agnostic; no
 * framework imports.
 */
import type { TextSegment } from 'ooxml-core/pptx';
import type { InlineTextSelection } from './inline-selection-utils.js';
export type ChangeCaseMode = 'sentence' | 'lower' | 'upper' | 'capitalize' | 'toggle';
/** Transform a plain-text string per the given Change Case mode. */
export declare function transformTextCase(text: string, mode: ChangeCaseMode): string;
/**
 * Apply a Change Case transform to a set of text segments, either within an
 * inline-editor selection range (mirrors {@link applyStyleToSelectedSegments})
 * or, when `selection` is `null`, across every segment's text.
 */
export declare function applyCaseTransformToSegments(segments: TextSegment[], selection: InlineTextSelection | null, mode: ChangeCaseMode): TextSegment[];
//# sourceMappingURL=text-case-transform.d.ts.map