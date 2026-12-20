import type { DocxLoadLimits, LoadedDocument } from 'ooxml-core/docx';
import { type EditorLocale } from './localization.js';
export declare function openProtected(host: HTMLElement, input: Uint8Array, limits: DocxLoadLimits | undefined, locale: EditorLocale, signal: AbortSignal): Promise<LoadedDocument>;
