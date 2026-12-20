import type { EditorView } from 'prosemirror-view';
/**
 * Shows `message` over the editor for a few seconds; screen readers announce it. A held
 * key only keeps it longer; another refused command replaces it, so it is announced again.
 */
export declare function showProtectionNotice(view: EditorView, message: string): void;
