/**
 * Human-readable diffing of a staged slides mutation, used by
 * {@link ProposalStore} to describe a pending write before it is applied.
 *
 * The diff is intentionally coarse: it reports slide-level and element-level
 * additions / removals / modifications rather than a character-precise patch,
 * which is enough for a chat surface to say "what will this change?".
 */
import type { PptxSlide } from 'ooxml-core/pptx';
import type { ProposalView } from './proposals.js';
/**
 * Produce a list of human-readable change lines describing the transition from
 * `before` to `after`. Returns an empty array when nothing changed.
 */
export declare function diffSlides(before: PptxSlide[], after: PptxSlide[]): string[];
/**
 * Rewrite one {@link diffSlides} line into plain language for a non-technical
 * reader, dropping the raw element id: `Slide 1: modify text el-9: "Title"`
 * becomes `Slide 1: update the text "Title"`. Lines without an element clause
 * (slide add/remove, notes, background) pass through unchanged. Safe to run on
 * any string; unrecognised shapes are returned as-is.
 */
export declare function humanizeDiffLine(line: string): string;
/** Whether "accept all" would do more than accepting one card: it skips what needs its own approval. */
export declare function canAcceptAllProposals(proposals: readonly ProposalView[]): boolean;
//# sourceMappingURL=proposals-diff.d.ts.map