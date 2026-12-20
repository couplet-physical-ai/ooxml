import type { DocumentModel } from 'ooxml-core/docx';
import type { PictureUrl } from './print-picture.js';
/** Sets or clears the page fill properties on `element` (the pages container). */
export declare function applyPrintPageFill(element: HTMLElement, model: DocumentModel, pictureUrl?: PictureUrl): void;
