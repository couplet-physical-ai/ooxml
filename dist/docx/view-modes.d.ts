import type { DocumentView, OutlineAction } from './document-views.js';
import type { PageControllerHost } from './page-controller.js';
type LayoutMode = Exclude<DocumentView, 'focus'>;
/** Switches projections around the same live editor and keeps each layout's scroll position. */
export declare class ViewModes {
    private readonly host;
    mode: LayoutMode;
    private presentation;
    private focus;
    private pending;
    private sequence;
    private readFrom;
    private outlineFrom;
    private readonly scroll;
    constructor(host: PageControllerHost);
    get active(): DocumentView;
    select(mode: DocumentView): void;
    private request;
    escape(): boolean;
    run(action: OutlineAction): void;
    sync(): void;
    disconnect(): void;
    private apply;
    /** Whether the keyboard focus is in the editor (its shadow tree included). */
    private ownsFocus;
    private syncControls;
}
export {};
