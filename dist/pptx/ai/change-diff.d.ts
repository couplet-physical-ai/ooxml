/**
 * Structured element-level diff for AI change animations. Given the deck's
 * slides before and after an AI edit, {@link diffChangedElements} returns a flat
 * list of what changed per element (added / removed / moved / resized /
 * restyled / text), with the old and new bounds where relevant. A binding turns
 * that list into on-canvas motion (glide old->new, fade/scale in-out) plus a
 * glow-pulse highlight, so the user watches the edit happen.
 *
 * Pure and framework-agnostic: no DOM, no timing. The animator
 * ({@link createAiChangeAnimator}) owns timing; the binding owns rendering.
 */
import type { PptxSlide } from 'ooxml-core/pptx';
/** What kind of change an element underwent. */
export type AiChangeKind = 'added' | 'removed' | 'moved' | 'resized' | 'restyled' | 'text';
/** Axis-aligned bounds in slide (CSS pixel) coordinates. */
export interface AiChangeBounds {
    x: number;
    y: number;
    width: number;
    height: number;
}
/** One element's change, with old/new bounds for motion. */
export interface AiElementChange {
    slideIndex: number;
    elementId: string;
    kind: AiChangeKind;
    /** Bounds before the edit (present for removed / moved / resized). */
    from?: AiChangeBounds;
    /** Bounds after the edit (present for added / moved / resized / restyled / text). */
    to?: AiChangeBounds;
}
/**
 * Diff two slide arrays into per-element changes. Slides are matched by id (then
 * falls back to index), elements by id. Returns an empty array when nothing an
 * animation would show changed.
 */
export declare function diffChangedElements(before: PptxSlide[], after: PptxSlide[]): AiElementChange[];
//# sourceMappingURL=change-diff.d.ts.map