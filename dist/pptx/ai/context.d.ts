/**
 * Deck-context builders: turn the live deck into compact text the model can
 * reason over. Two granularities are offered - a whole-deck {@link buildDeckOutline}
 * and a single-slide {@link buildSlideMarkdown} (via core's PptxMarkdownConverter,
 * with a rough token budget so a large deck never blows the context window).
 */
import type { PptxSlide } from 'ooxml-core/pptx';
import type { PptxAiDeckMeta } from './bridge.js';
/** Estimate the token cost of a string. */
export declare function estimateTokens(text: string): number;
/** Truncate `text` so it fits within `maxTokens`, appending a marker if cut. */
export declare function clampToTokenBudget(text: string, maxTokens: number): string;
/** Best-effort slide title: the first non-empty text on the slide. */
export declare function slideTitle(slide: PptxSlide): string | undefined;
/**
 * Build a compact, whole-deck outline: one line per slide with its title and a
 * breakdown of element types. Honours an optional slide cap and a token budget.
 */
export declare function buildDeckOutline(slides: PptxSlide[], meta: PptxAiDeckMeta, options?: {
    maxSlides?: number;
    maxTokens?: number;
}): string;
/**
 * Render a single slide to markdown via the core converter. Falls back to a
 * plain-text extraction if conversion fails (e.g. an exotic element). Never
 * writes to disk (uses a null filesystem) and is capped by a token budget.
 */
export declare function buildSlideMarkdown(slides: PptxSlide[], slideIndex: number, meta: PptxAiDeckMeta, options?: {
    includeSpeakerNotes?: boolean;
    maxTokens?: number;
}): Promise<string>;
//# sourceMappingURL=context.d.ts.map