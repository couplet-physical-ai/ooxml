import type { EditorView } from 'prosemirror-view';
import { type ReplaceFormatPatch } from 'ooxml-core/docx';
import { type FindOptions, type FindScope } from 'ooxml-core/docx/ui';
import { findDocumentMatches } from './search-document.js';
import { type SearchStoryHost } from './search-story-replace.js';
import { type SearchResult, type SearchStoryInfo } from './search-result.js';
export type { SearchStoryHost } from './search-story-replace.js';
export type { FindScope } from 'ooxml-core/docx/ui';
export type { SearchResult, SearchStoryInfo } from './search-result.js';
export interface SearchMatch {
    from: number;
    to: number;
}
export interface SearchStatus {
    query: string;
    /** True when active Format > Font/Paragraph/Style criteria are set (enables format-only Find). */
    hasFormat: boolean;
    count: number;
    active: number;
    readOnly: boolean;
    /** The query is a wildcard pattern Word would reject; nothing matches it. */
    invalid: boolean;
    /** The story of the active match, when there is one. */
    story?: SearchStoryInfo;
    /** The Find In choice the search is limited to (`all` searches every story). */
    scope: FindScope;
}
/** The Find options of the dialog: Match case, whole words, wildcards and the rest of More >>. */
export type SearchOptions = FindOptions;
/**
 * Find and Replace over the body and, given a story host, the other stories in Word's order (see
 * `findStories`): Find Next runs off the end of one story into the next and wraps to the body.
 */
export declare class SearchController {
    private readonly getView;
    private readonly stories?;
    private query;
    private options;
    private units;
    private matches;
    private activeIndex;
    private invalid;
    private placed;
    private scope;
    constructor(getView: () => EditorView | undefined, stories?: SearchStoryHost | undefined);
    get status(): SearchStatus;
    /** Limits Find, Replace and the results to one Find In choice (`all`, the default, is every story). */
    setScope(scope: FindScope): SearchStatus;
    /** The Find In choices this document has, in the dialog's order (Main Document always). */
    scopes(): Exclude<FindScope, 'all'>[];
    /** Every match with its story and context, in search order. */
    results(): SearchResult[];
    /** Selects the match at `index` of `results()`, as Find Next would reach it. */
    selectResult(index: number): SearchMatch | null;
    search(query: string, options?: SearchOptions): SearchStatus;
    refresh(): SearchStatus;
    findNext(): SearchMatch | null;
    findPrevious(): SearchMatch | null;
    replaceOne(replacement: string, replaceFormat?: ReplaceFormatPatch): boolean;
    replaceAll(replacement: string, replaceFormat?: ReplaceFormatPatch): number;
    /** A placed match, the open story's selection, or the body caret, as a search-order position. */
    private cursor;
    /** Where a selection is: the open story editor, or the body (`main`). */
    private selectionHost;
    private currentPlaced;
    private indexAtSelection;
    private select;
    /** Replaces the matches, one undoable step per story; the count replaced, 0 if invalid. */
    private replace;
}
/** Every match of a query in the document, as ranges (Find without its replacement details). */
export declare function findTextMatches(doc: Parameters<typeof findDocumentMatches>[0], query: string, options?: SearchOptions): SearchMatch[];
