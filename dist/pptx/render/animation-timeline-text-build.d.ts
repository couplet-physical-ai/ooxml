/**
 * `animation-timeline-text-build`: pure expansion of text-build animations
 * (by-paragraph / by-word / by-char) into staggered per-segment sub-animations.
 *
 * @module render/animation-timeline-text-build
 */
import type { PptxNativeAnimation, PptxTextBuildType } from 'ooxml-core/pptx';
import type { TextBuildSegmentCounts } from './animation-timeline-text-build-pieces.js';
export type { TextBuildSegmentCounts } from './animation-timeline-text-build-pieces.js';
export { TEXT_BUILD_ID_SEP } from './animation-timeline-text-build-pieces.js';
/**
 * Count paragraphs, words and characters from an element's text segments.
 * Paragraph boundaries are segments whose text is exactly `"\n"`. A
 * paragraph's outline level comes from its first segment's
 * `paragraphLevel` (mirroring the `bulletInfo` convention), defaulting to 0.
 */
export declare function countTextSegments(textSegments: ReadonlyArray<{
    text: string;
    paragraphLevel?: number;
}>): TextBuildSegmentCounts;
/**
 * The build granularity an animation actually wants, from either of the two
 * places OOXML records it.
 *
 * `p:bldP/@build` (parsed to `buildType`) is the slide-level text build, but
 * PowerPoint's "Effect Options > Animate text: By letter / By word" writes
 * `p:iterate` on the effect's own `p:cTn` instead. Only the first was honoured,
 * so a title authored to fade in letter by letter faded in as one block
 * (issue #106). `p:iterate type="el"` means "as one object" and stays
 * unexpanded.
 */
export declare function effectiveTextBuildType(anim: Pick<PptxNativeAnimation, 'buildType' | 'iterate'>): PptxTextBuildType | undefined;
/**
 * Expand text-build animations into per-paragraph, per-word or per-character
 * sub-element animations.
 *
 * - **byParagraph**: each paragraph becomes its own click-group entry (trigger: onClick).
 * - **byWord**: words within each paragraph stagger with afterPrevious within same click.
 * - **byChar**: characters stagger with afterPrevious within same click.
 *
 * @param animations - Original animations (some may have `buildType` set).
 * @param segmentCounts - Map of elementId → segment counts from `countTextSegments()`.
 * @returns Expanded animation list with composite target IDs.
 */
export declare function expandTextBuildAnimations(animations: ReadonlyArray<PptxNativeAnimation>, segmentCounts: ReadonlyMap<string, TextBuildSegmentCounts>): PptxNativeAnimation[];
//# sourceMappingURL=animation-timeline-text-build.d.ts.map