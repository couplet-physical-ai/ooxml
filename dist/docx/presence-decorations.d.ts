import { DecorationSet } from 'prosemirror-view';
import type { EditorState } from 'prosemirror-state';
import { type EditorLocale } from './localization.js';
import type { PeerPresence } from './presence.js';
/** Inline selection highlights and labelled cursors for remote peers. */
export declare function peerDecorations(doc: EditorState['doc'], peers: Map<string, PeerPresence>, locale: EditorLocale): DecorationSet;
/** Shared cursor DOM for step and Yjs collaboration. */
export declare function peerCursor(peer: {
    name: string;
    color: string;
}, locale: EditorLocale): HTMLElement;
/** Update a keyed widget in place when profile or display locale changes. */
export declare function updatePeerCursor(cursor: HTMLElement, peer: {
    name: string;
    color: string;
}, locale: EditorLocale): void;
