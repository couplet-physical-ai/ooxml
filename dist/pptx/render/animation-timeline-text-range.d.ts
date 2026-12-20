/**
 * `animation-timeline-text-range`  -  scopes an animation carrying a `p:txEl`
 * text-level target (`p:pRg` paragraph range or `p:charRg` character range,
 * ECMA-376 S19.5.86 CT_TLTextTargetElement) to just the paragraphs/characters
 * it names, instead of the whole text-box element.
 *
 * Reuses the SAME `<elementId>::p<i>` / `<elementId>::c<p>-<c>` composite-id
 * scheme `expandTextBuildAnimations` already emits for staged text builds:
 * every binding's text renderer already knows how to look up those ids (see
 * `text-build-spans.ts`), so scoping a plain entrance/emphasis/exit effect
 * to a paragraph or character range needs no new rendering plumbing, only
 * this expansion.
 *
 * @module render/animation-timeline-text-range
 */
import type { PptxNativeAnimation } from 'ooxml-core/pptx';
import type { TextBuildSegmentCounts } from './animation-timeline-text-build.js';
/**
 * Expand every animation carrying a `p:txEl` (`textTarget`) into per-paragraph
 * or per-character sub-animations scoped to the named range, using the
 * element's segment counts to clamp/interpret the range. Animations without a
 * `textTarget`, or whose target element has no known segment counts, pass
 * through unchanged (falling back to the pre-existing whole-element scope).
 *
 * @param animations - Native animations, some carrying `textTarget`.
 * @param segmentCounts - Map of elementId -> segment counts (see
 *        `countTextSegments`); the SAME map `expandTextBuildAnimations` uses.
 */
export declare function expandTextRangeAnimations(animations: ReadonlyArray<PptxNativeAnimation>, segmentCounts: ReadonlyMap<string, TextBuildSegmentCounts>): PptxNativeAnimation[];
//# sourceMappingURL=animation-timeline-text-range.d.ts.map