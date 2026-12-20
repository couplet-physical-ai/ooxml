import type { PptxSlide } from 'ooxml-core/pptx';
import { type Translator } from '../i18n/translator.js';
/** Offered to the host before following a text-run or shape hyperlink. */
export interface HyperlinkClickEvent {
    url?: string;
    action?: string;
    /** Zero-based destination in the deck's slide order. */
    targetSlideIndex?: number;
    elementId?: string;
}
/** Return false to cancel navigation, including the browser's default action. */
export type HyperlinkClickHandler = (link: HyperlinkClickEvent) => boolean | void;
export interface ViewerHyperlinkState {
    slide: PptxSlide | undefined;
    slideCount: number;
    currentSlideIndex: number;
    editable: boolean;
    presenting: boolean;
}
export interface ViewerHyperlinkNavigation {
    getState(): ViewerHyperlinkState;
    goToSlide(index: number): void;
    translate?: Translator;
    onHyperlinkClick?: HyperlinkClickHandler;
    /** Ask before an external link opens; may answer later (an in-app dialog), the link then opens on true. */
    confirmExternalHyperlink?(url: string): boolean | Promise<boolean>;
}
/** The same marker is emitted by every binding's linked text-run renderer. */
export declare const RUN_HYPERLINK_ATTR = "data-pptx-hyperlink";
/**
 * Follow links on the live slide, before element selection or show advancement.
 * The model retains relationship targets for saving; the shared run descriptor
 * and action resolver decide navigation. Static previews and reflection copies
 * never get this behavior. Editable slides keep Ctrl/Cmd+Click for actions.
 */
export declare function attachViewerHyperlinks(root: HTMLElement, navigation: ViewerHyperlinkNavigation): () => void;
//# sourceMappingURL=viewer-hyperlinks.d.ts.map