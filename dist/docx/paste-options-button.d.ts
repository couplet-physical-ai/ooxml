/**
 * The Paste Options button Word shows at the end of a pasted range, and its menu (the shared
 * `office-ui-context-menu`): Keep Source Formatting, Merge Formatting, Keep Text Only. Ctrl on
 * its own opens the menu while the button shows; Escape withdraws it.
 */
import { Plugin } from 'prosemirror-state';
import { type OfficeMenuItem } from '../controls.js';
import { type EditorLocale } from './localization.js';
import { type PastedRange } from './paste-options.js';
export interface PasteOptionsButtonHost {
    /** Where the button and its menu are appended (inside the shadow root, for the theme). */
    container(): HTMLElement | undefined;
    locale(): EditorLocale;
}
/** The menu rows for `range`: the current choice is checked, HTML choices need HTML. */
export declare function pasteOptionItems(range: PastedRange, locale: EditorLocale): OfficeMenuItem[];
/** Draws the Paste Options button for the body editor. */
export declare function pasteOptionsButtonPlugin(host: PasteOptionsButtonHost): Plugin;
