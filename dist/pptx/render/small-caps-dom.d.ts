/**
 * Small caps in an editable DOM (the inline text and list editors), loaded on demand by
 * `small-caps-editor`: a small-caps run's span holds its text as nested part spans, each lowercase
 * part as capitals at PowerPoint's size, so editing shows the text as view mode draws it. The text
 * content stays the source text, which is what every editor reads back. Typing changes which
 * letters are lowercase, so an editor surface re-splits the runs it holds on input and puts the
 * caret back on the same character.
 *
 * It imports nothing at run time: what it draws with comes from the caller (`SmallCapsTools`),
 * so the view's text code stays in the view's chunk.
 *
 * @module render/small-caps-dom
 */
import type { TextSegment } from 'ooxml-core/pptx';
import type { SmallCapsTools } from './small-caps-editor.js';
import type { RunFontSpec } from './text-metric-tracking.js';
/**
 * Draw an editor run `span` (styled as the run, holding its text) in small caps as view mode
 * nests it (its strike one line over the run, or on each part), and re-split it whenever
 * `surface` (else the span's editable ancestor) is typed into (not mid-composition).
 */
export declare function fillSmallCapsRun(span: HTMLElement, font: RunFontSpec, segmentStyle: TextSegment['style'], surface: HTMLElement | undefined, tools: SmallCapsTools, track: boolean): void;
/** Re-split every small-caps run under `root` whose text changed since it was drawn. */
export declare function resplitSmallCapsRuns(root: ParentNode): void;
//# sourceMappingURL=small-caps-dom.d.ts.map