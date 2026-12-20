import type { DocumentModel } from 'ooxml-core/docx';
import type { PictureSource } from './picture-paint.js';
/** Footnotes then endnotes, read-only, rendered at the end of the continuous surface. */
export declare function buildNotesElement(model: DocumentModel, locale: string, pictureUrl?: PictureSource): HTMLElement | null;
