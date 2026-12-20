import { type EditorLocale } from './localization.js';
import type { OutlineAction } from './document-views.js';
import type { OutlineAvailability } from './view-outline-rules.js';
export type OutlineKey = Exclude<OutlineAction['key'], 'level'>;
export declare function mountOutlineRibbon(toolbar: HTMLElement, locale: EditorLocale): {
    sync(nextLevel: number, formatting: boolean, firstLine: boolean, { enabled, reasons, levels, paragraphLevel: selectedLevel }: OutlineAvailability, locale: EditorLocale): void;
    dispose(): void;
} | undefined;
