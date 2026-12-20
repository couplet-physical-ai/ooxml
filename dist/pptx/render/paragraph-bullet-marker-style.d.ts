/**
 * The bullet marker's own inline style: colour, typeface, weight/slant, size,
 * and the box that reserves the hanging distance.
 *
 * Split out of `paragraph-run-build.ts` (which stays focused on the run
 * builder itself) to keep both files under this repo's ~300-LOC guideline.
 */
import type { TextSegment } from 'ooxml-core/pptx';
import type { ParagraphBulletResult } from './bullet-list.js';
import type { RunStyle } from './text-run-style.js';
export declare function buildBulletMarkerStyle(bullet: ParagraphBulletResult | undefined, firstSeg: TextSegment | undefined, fontScale: number, textIndentPx: number | undefined): RunStyle;
//# sourceMappingURL=paragraph-bullet-marker-style.d.ts.map