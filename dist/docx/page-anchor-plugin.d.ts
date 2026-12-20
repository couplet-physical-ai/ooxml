import { Plugin } from 'prosemirror-state';
import type { PicturePlacement } from 'ooxml-core/docx';
/** What a drawing placed against the page needs: its vertical frame, offset or alignment and height. */
export interface PageAnchor extends Pick<PicturePlacement, 'relativeFromV' | 'offsetYPx' | 'offsetYPercent' | 'alignV' | 'effectExtentPx' | 'alignToTwips'> {
    offsetFromEffectBounds?: true;
    heightPx: number;
    /** Set through `margin-top` (a wrapping float) rather than `top`. */
    flow: boolean;
}
/** Plain offsets from the paragraph can already be expressed by the frame's CSS. */
export declare function pageAnchorOf(placement: PicturePlacement, heightPx: number): PageAnchor | undefined;
interface Page {
    heightPx: number;
    marginTopPx: number;
    marginBottomPx: number;
}
/**
 * The top of a paragraph on its page, from its top in the flowed text (`y`), the flowed tops of the
 * page breaks before it, and the page's text height.
 */
export declare function paragraphTopOnPage(y: number, breaks: readonly number[], page: Page): number;
/** Sets the top of every page-anchored drawing in `root`, the editing surface. */
export declare function placePageAnchors(root: HTMLElement): void;
/** Keeps page-anchored drawings at their page positions as the text flows and changes. */
export declare function pageAnchorPlugin(): Plugin;
export {};
