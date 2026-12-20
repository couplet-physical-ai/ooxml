import type { EditorState } from 'prosemirror-state';
import { type EditorLocale } from './localization.js';
export declare function buildPictureFormatPanel(panel: HTMLElement): void;
/** Shows the tab while a picture is selected (switching to it on entry) and fills its controls. */
export declare function syncPictureFormat(toolbar: HTMLElement, state: EditorState, editable: boolean, locale?: EditorLocale): void;
