import { type DocumentModel } from 'ooxml-core/docx';
import type { EditorView } from 'prosemirror-view';
import { type EditorLocale } from './localization.js';
import type { SearchStoryHost } from './search-controller.js';
export interface HeadingNavigatorHost {
    model(): DocumentModel;
    view(): EditorView | undefined;
    goTo(blockId: string): void;
    close(): void;
    /** The document's stories: given, the pane has a search box and a Results list. */
    stories?: SearchStoryHost;
}
/**
 * Body headings in document order; shared TOC style resolution handles inherited heading styles.
 * A query in the search box shows the Results list in their place.
 */
export declare class HeadingNavigator {
    private readonly host;
    readonly element: HTMLElement;
    private readonly title;
    private readonly closeButton;
    private readonly tree;
    private readonly empty;
    private readonly collapsed;
    private locale;
    private entries;
    private selected;
    private readonly results?;
    constructor(host: HeadingNavigatorHost);
    /** The Results list replaces the headings while the search box holds a query. */
    private showResults;
    get isOpen(): boolean;
    setOpen(open: boolean): void;
    private lastSyncedModel;
    private lastSyncedLabels;
    sync(locale: EditorLocale): void;
    private rebuild;
    private items;
    private toggle;
    private updateVisibility;
    private mark;
    private onKey;
}
