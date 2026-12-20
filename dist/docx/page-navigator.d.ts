import { type EditorLocale } from './localization.js';
/** What the navigator needs from the Print Layout view and the element. */
export interface PageNavigatorHost {
    /** Laid-out page sheets in order; empty until a layout exists. */
    pages(): HTMLElement[];
    pageSnapshot?(index: number): HTMLElement | undefined;
    /** Changes whenever the layout was rebuilt. */
    version(): number;
    goTo(page: number): void;
    close(): void;
}
export interface PageNavigatorState {
    /** Print Layout is the active view. */
    active: boolean;
    /** Current page and total, or null while no layout exists. */
    status: {
        current: number;
        total: number;
    } | null;
    locale: EditorLocale;
}
export declare const THUMBNAIL_WIDTH = 120;
/**
 * Collapsible left rail of scaled page thumbnails. Thumbnails are clones of the Print Layout
 * sheets, drawn only while near the rail's viewport, so large documents stay cheap. Pagination
 * comes from the approximate layout engine, so the rail says so rather than implying Word parity.
 */
export declare class PageNavigator {
    private readonly host;
    readonly element: HTMLElement;
    private readonly heading;
    private readonly closeButton;
    private readonly message;
    private readonly list;
    private thumbs;
    private observer?;
    private open;
    private built;
    private marked;
    private labels;
    private state;
    constructor(host: PageNavigatorHost);
    get isOpen(): boolean;
    get pageCount(): number;
    /** The 1-based page currently marked, or 0 when no thumbnails exist. */
    get currentPage(): number;
    setOpen(open: boolean): void;
    /** Called after every layout, scroll and locale change; cheap when nothing moved. */
    sync(state: PageNavigatorState): void;
    private render;
    private relabelChrome;
    private relabelThumbs;
    private clear;
    private rebuild;
    private createThumb;
    private draw;
    private hasFocus;
    /** Highlights `page` and, unless focus is inside the rail, makes it the tab stop and scrolls to it. */
    private mark;
    private setStop;
    /** Scrolls only the rail's own list, never an ancestor (`scrollIntoView` would move the page). */
    private reveal;
    private indexOf;
    private onKey;
}
