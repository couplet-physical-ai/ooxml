import type { EditorState } from 'prosemirror-state';
import type { LanguageField, MultilingualAction } from './multilingual-commands.js';
export type { LanguageField, MultilingualAction };
export { applyMultilingualAction } from './multilingual-commands.js';
export declare function createMultilingualControls(locale?: string): HTMLElement;
export declare function syncMultilingualControls(toolbar: HTMLElement, state: EditorState): void;
