import type { DocumentModel, ReviewDisplayMode } from 'ooxml-core/docx';
import type { PictureSource } from './picture-paint.js';
/** Update inactive previews without rebuilding or closing an active story editor. */
export declare function refreshStoryPreviews(model: DocumentModel, sectionIndex: number, elements: {
    headers: HTMLElement | undefined;
    footers: HTMLElement | undefined;
    notes: HTMLElement | undefined;
}, mode: ReviewDisplayMode, pictureUrl?: PictureSource): void;
