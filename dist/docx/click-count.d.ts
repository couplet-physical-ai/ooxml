import { Plugin } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
/** Forgets ProseMirror's last click when the browser counts this press as a first click. */
export declare function resetClickCount(view: EditorView, event: MouseEvent): boolean;
/** Makes every editor's double and triple clicks the browser's (see `resetClickCount`). */
export declare const browserClickCountPlugin: () => Plugin<any>;
