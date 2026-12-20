import type { ParagraphRun } from '../../index.js';
/**
 * Append a run's text content into `host`, honouring shared's per-script font
 * split (`run.scriptRuns`), measured tab-stop layout (`run.tabLines`) and
 * `u="words"` per-word underline pieces (`run.underlineWordPieces`, a ruby
 * run; `piece.words`, a tab piece) when any is present.
 *
 * The descriptors come from `pptx-viewer-shared`'s `buildParagraphs` (the
 * per-script split was React-only before this helper existed: CJK, Arabic,
 * Hebrew and Thai text rendered in the wrong typeface here; the tab layout was
 * likewise React-only, so a TOC-style row lost its leader dots and right-
 * aligned page number). Used for the run's span / anchor / ruby base text, so
 * all three carry the same content logic.
 */
export declare function appendRunContent(doc: Document, host: HTMLElement, run: ParagraphRun): void;
//# sourceMappingURL=text-run-content.d.ts.map