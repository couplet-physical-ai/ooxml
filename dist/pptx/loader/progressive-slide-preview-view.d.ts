/**
 * The opening view of a progressive load (`progressive-slide-preview.ts`): the first slide shown
 * large and the first thumbnails, drawn with the DOM slide renderer while the rest of the deck
 * parses. Loaded with the renderer on the first preview, so a load that never shows one (a short
 * deck, a binding without a preview host) never downloads it.
 *
 * The preview does not wait for the host's fonts (`fonts`) or a deck's webfonts: holding the
 * first paint for them (up to `HOST_FONTS_WAIT_MS`, 3 s, for a slow URL entry) would defeat a
 * view whose job is to show something at once. It draws with what the page has and redraws what
 * it drew when the page's faces change (`onFontSetChange`: host fonts settling, removed or
 * replaced, and webfonts finishing with `loadingdone`), once per frame, so the measured text
 * (tracking, baselines, WordArt outlines) describes the faces the deck is then shown with.
 *
 * @module loader/progressive-slide-preview-view
 */
import type { PptxHandler, PptxHandlerLoadOptions } from 'ooxml-core/pptx';
import type { Translator } from '../i18n/translator.js';
type SlideProgress = Parameters<NonNullable<PptxHandlerLoadOptions['onSlideLoaded']>>[0];
/** Build the opening view in `host` for a deck of `progress.total` slides. */
export declare function makePreview(host: HTMLElement, t: Translator, progress: SlideProgress): {
    addSlide: (handler: PptxHandler, { slide, index }: SlideProgress, checkCurrent: () => void, waitForOpeningPaint?: () => Promise<void>) => Promise<void>;
    dispose: () => void;
};
export {};
//# sourceMappingURL=progressive-slide-preview-view.d.ts.map