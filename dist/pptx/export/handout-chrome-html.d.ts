/**
 * HTML markup for a resolved `HandoutMasterChrome` (see `handout-master-chrome.ts`):
 * the background paint, the header/footer/date/page-number boxes, and (when
 * the master supplies them) absolutely-positioned slide cells. Split out of
 * `print-document.ts` (already over this repo's 300-LOC-per-file guideline)
 * so `buildHandoutsHtml` there stays a thin per-page loop.
 *
 * All rects are page fractions (`0..1`); painted as percentages against a
 * `.handout-chrome-frame` wrapper the caller sizes to the printable page.
 */
import type { MasterPageRect } from '../render/master-page-layout.js';
import type { HandoutMasterChrome } from './handout-master-chrome.js';
/** Inline `style` background declarations for a chrome-bearing `.page` section. */
export declare function handoutBackgroundStyle(chrome: HandoutMasterChrome): string;
/** Markup for the header/footer/date/page-number text boxes, empty string when none apply. */
export declare function handoutChromeBoxesHtml(chrome: HandoutMasterChrome): string;
/**
 * Slide cells positioned from the master's own placeholder rects rather than
 * the app-computed CSS grid. Only called when `chrome.slideRects` is set
 * (the master authored positioned slide-image placeholders).
 */
export declare function handoutSlideRectCellsHtml(pageImages: (string | undefined)[], slideRects: MasterPageRect[], slideIndices: number[], pageStartIndex: number): string;
/**
 * Whether the resolved chrome has anything at all to paint (background,
 * any text box, or custom slide rects). When `false`, the caller should skip
 * the chrome wrapper entirely and render the plain existing markup, keeping
 * output byte-identical for callers that don't pass a handout master.
 */
export declare function hasHandoutChrome(chrome: HandoutMasterChrome): boolean;
//# sourceMappingURL=handout-chrome-html.d.ts.map