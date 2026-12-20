import type { EditorView } from 'prosemirror-view';
import type { EditorHost } from './editor-host.js';
export declare const DOCUMENT_VIEWS: readonly [readonly ['draft', 'Draft'], readonly ['print', 'Print Layout'], readonly ['web', 'Web Layout'], readonly ['read', 'Read Mode'], readonly ['outline', 'Outline'], readonly ['focus', 'Focus']];
export type DocumentView = (typeof DOCUMENT_VIEWS)[number][0];
export declare function isDocumentView(value: string): value is DocumentView;
export type OutlineAction = {
    type: 'outline';
    key: 'level' | 'paragraphLevel';
    value: number;
} | {
    type: 'outline';
    key: 'promote' | 'demote' | 'up' | 'down' | 'expand' | 'collapse' | 'format' | 'firstLine' | 'close';
};
export interface ViewHost extends EditorHost {
    canvas: HTMLElement;
    paper: HTMLElement;
    frame: HTMLElement;
    toolbar: HTMLElement | undefined;
    leave(): void;
    reviewAuthor?(): string;
    collaborating?(): boolean;
    /** `customization.forceTrackChanges`: structural edits are tracked whatever the document says. */
    forcesTracking?(): boolean;
    revisionIds?(): ((kind: string) => string) | undefined;
}
export interface ViewPresentation {
    sync?(view: EditorView | undefined): void;
    run?(action: OutlineAction): void;
    /** Closes a layer the view owns; true when Escape was used. */
    escape?(): boolean;
    dispose(): void;
}
export declare function mountViewStyle(host: ViewHost, css: string): HTMLStyleElement;
