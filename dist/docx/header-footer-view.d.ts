import type { DocumentModel } from 'ooxml-core/docx';
import type { PictureSource } from './picture-paint.js';
/** The selected section drives the header/footer preview on this continuous surface. */
export declare function buildHeaderElement(model: DocumentModel, locale: string, sectionIndex?: number, pictureUrl?: PictureSource): HTMLElement | null;
export declare function buildFooterElement(model: DocumentModel, locale: string, sectionIndex?: number, pictureUrl?: PictureSource): HTMLElement | null;
