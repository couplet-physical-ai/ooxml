import { Plugin, PluginKey } from 'prosemirror-state';
import { DecorationSet } from 'prosemirror-view';
export declare const bookmarkMarksKey: PluginKey<DecorationSet>;
/** Draws each bookmark's brackets (shown by `data-show-bookmarks` on the paper). */
export declare function bookmarkMarksPlugin(): Plugin<DecorationSet>;
