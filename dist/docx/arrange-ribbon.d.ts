import type { EditorState } from 'prosemirror-state';
import { type EditorLocale } from './localization.js';
export declare const WRAPS: Array<[string, string]>;
export declare function textDirectionMenu(inline?: boolean): HTMLDivElement;
export declare function buildArrangeGroup(kind?: 'picture' | 'shape'): HTMLDivElement;
export declare function syncArrange(toolbar: HTMLElement, state: EditorState, editable: boolean, locale: EditorLocale, printLayout: boolean): void;
