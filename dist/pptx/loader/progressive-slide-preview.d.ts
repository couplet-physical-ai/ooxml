import type { PptxHandler, PptxHandlerLoadOptions } from 'ooxml-core/pptx';
import type { Translator } from '../i18n/translator.js';
type SlideProgress = Parameters<NonNullable<PptxHandlerLoadOptions['onSlideLoaded']>>[0];
export declare const PREVIEW_THUMBNAIL_COUNT = 6;
interface PreviewOptions {
    getRoot(): HTMLElement | null | undefined;
    isCurrent(): boolean;
    translate: Translator;
    initialSlide?: number | undefined;
}
/** Keep the opening view separate from the editable model until the entire load succeeds. */
export declare function createProgressiveSlidePreview(options: PreviewOptions): {
    show(handler: PptxHandler, progress: SlideProgress): Promise<void>;
    dispose(): void;
};
export {};
//# sourceMappingURL=progressive-slide-preview.d.ts.map