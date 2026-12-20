import type { EditorView } from 'prosemirror-view';
import { type SearchStoryHost } from './search-controller.js';
import { type EditorLocale } from './localization.js';
export declare const navigationResultsStyle = ".dve-nav-search{display:flex;flex-direction:column;gap:6px;padding:0 12px 8px}.dve-nav-search input{box-sizing:border-box;width:100%;height:29px;padding:4px 7px;border:1px solid var(--line,#ddd);border-radius:3px;background:var(--surface,#fff);color:var(--ink,#222);font:inherit}.dve-nav-results-status{color:var(--muted,#666);font-size:12px}.dve-nav-results{overflow:auto;flex:1;margin:0;padding:4px 8px;list-style:none}.dve-nav-results[hidden],.dve-nav-results-status[hidden]{display:none}.dve-nav-result{display:block;width:100%;margin:0 0 4px;padding:6px 8px;border:1px solid transparent;border-radius:3px;background:none;color:inherit;font:inherit;text-align:left;cursor:pointer}.dve-nav-result:hover{background:var(--hover,#f2f4f7)}.dve-nav-result[aria-current=true]{border-color:var(--blue,#1769aa);background:var(--blue-soft,#e5f0fc)}.dve-nav-result-story{display:block;color:var(--muted,#666);font-size:11px}.dve-nav-result strong{font-weight:700}@media (forced-colors:active){.dve-nav-result[aria-current=true],.dve-nav-result[aria-current=true] .dve-nav-result-story{forced-color-adjust:none;border-color:Highlight;background:Highlight;color:HighlightText}}";
export declare class NavigationResults {
    private readonly changed;
    readonly element: HTMLDivElement;
    /** The list, placed by the pane where its headings tree goes. */
    readonly list: HTMLUListElement;
    private readonly input;
    private readonly status;
    private readonly controller;
    private locale;
    private signature;
    constructor(getView: () => EditorView | undefined, stories: SearchStoryHost, changed: () => void);
    /** Whether the search box holds a query, so the list stands in for the headings. */
    get active(): boolean;
    setLocale(locale: EditorLocale): void;
    /** Searches again (the document or the query changed) and redraws the list. */
    refresh(locale: EditorLocale): void;
    private render;
    private item;
}
